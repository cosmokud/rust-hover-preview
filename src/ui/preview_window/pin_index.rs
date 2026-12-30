//! Background per-pin frame index for animated GIF/APNG/WebP: decodes the run once at one proxy size
//! and holds every frame so a track drag answers any frame at once instead of walking from frame 0.
//!
//! WHY: GIF/WebP frames are delta-coded and carry no frame index (`src/formats/animation_frames.rs`
//! only walks container timing), so a decode of frame n is a decode of every frame before it. On a
//! drag that is a walk per column of the track: a few ms for GIF (patches composited into one
//! canvas, scaled once) and tens of ms for WebP (every frame a whole `VP8` image decoded into
//! libwebp's canvas); going back four frames costs the walk again. Indexing reads the run once in
//! the background and keeps every frame, so the walk is paid once per pin, not once per press.
//!
//! CONTRACT:
//! - Fallback only: no index when the player already holds the run whole (`MediaData::is_fully_loaded`
//!   and `frames.len() >= total` in `start`) or when the whole run fits the shared budget
//!   (`retained_bytes`); the player's own run is then the single source and a hand's frame is a
//!   playhead move (`show_the_frame_of`).
//! - Kinds: `AnimatedGif`, `AnimatedApng`, `AnimatedWebP` only — the three whose walks decode from
//!   the file's first frame. HEIF/JXL sequences are held whole by the engine (`load_animated_heif`,
//!   `load_animated_jxl`).
//! - Held size: the pin's display size when the run fits `index_room`, else scaled down by
//!   `proxy_size_in` (never narrower than `INDEX_PROXY_MIN_WIDTH`) and capped at `max_frames`.
//! - One walk per pin: `start` no-ops for the same path/version/proxy size/room already held or in
//!   flight; `forget` cancels in-flight work.
//! - A proxy frame is drawn scaled up: shape is exact, detail is not, which is what a drag reading a
//!   position in the file needs.
//! - Frames are keyed by their index in the file (`ImageFrame::file_index`), never by slot in the
//!   possibly partial `frames` vec; undecoded or failed frames stay `None` holes.
//!
//! XREF: `src/ui/preview_window/pin_playback.rs::{show_the_frame_of, show_the_frame_of_the_file}`;
//! `src/ui/preview_window/media_data.rs::MediaData::{retained_room, current_frame_of_file}.`

use super::*;

/// Animated-image budget in bytes: `Performance -> Memory -> Animated Image`
/// (`animated_webp_budget_bytes`, `animated_webp_budget_mb`).
///
/// Shared with the player's own run (see `index_room`, `MediaData::retained_room`): decides whether
/// frames are held at the pin's own size or a proxy that fits.
pub(super) fn retained_bytes() -> usize {
    crate::config::config::animated_webp_budget_bytes()
}

/// Floor under a proxy frame's width in pixels: below this a frame is a smear rather than a place in
/// the file. A run too long to fit at this width is cut to the leading frames that fit
/// (`max_frames`), not drawn narrower.
const INDEX_PROXY_MIN_WIDTH: u32 = 96;

/// A held or in-flight run of one file at one proxy size.
struct Index {
    path: PathBuf,
    version: FileVersion,
    /// Proxy width in pixels; part of the run's identity (a box change computes another width and
    /// `start` replaces the run).
    width: u32,
    height: u32,
    /// Walk generation filling this run (matches `INDEX_WALK` at spawn). `push` rejects frames from
    /// any other walk, so a superseded thread cannot write into the replacement run.
    walk: u64,
    /// Budget room in bytes the run was sized against; a changed setting starts a new run.
    room: usize,
    /// Frame cap: `room / frame_bytes`, min 1 (`max_frames`). The walk stops at this index.
    max_frames: usize,
    /// Frames by index in the file; `None` = not reached yet or undecodable (hole kept).
    frames: Vec<Option<Arc<ImageFrame>>>,
}

static INDEX: Lazy<Mutex<Option<Index>>> = Lazy::new(|| Mutex::new(None));

/// Current walk generation: bumped by `start` (new run) and `forget` (take-down). A walk thread checks
/// its own id against this on every frame and stops when superseded (see `start`'s `push`).
static INDEX_WALK: AtomicU64 = AtomicU64::new(0);

/// Bytes of frames the index currently holds, subtracted from a pinned animation's player budget in
/// `MediaData::retained_room` (`src/ui/preview_window/media_data.rs`).
static INDEX_HELD_BYTES: AtomicUsize = AtomicUsize::new(0);

/// Bytes held by the index's run (see `MediaData::retained_room`).
pub(super) fn held_bytes() -> usize {
    INDEX_HELD_BYTES.load(Ordering::Acquire)
}

/// Room in bytes a new index walk may fill: `budget - min(media_bytes, budget / 2)`.
///
/// CONTRACT: player + index together stay within `budget`. The player's share is capped at half the
/// budget while sizing the index, so a nearly full player run still leaves the index half the budget
/// for a drag frame; the player's run is then reduced to `budget - index held` as the index fills
/// (`MediaData::retained_room`). A player holding nothing leaves the whole budget to the index.
fn index_room(budget: usize, media_bytes: usize) -> usize {
    budget.saturating_sub(media_bytes.min(budget / 2))
}

/// Start the background frame walk for `path` if an index is owed; otherwise no-op.
///
/// `display` is the pin's draw size in pixels; `total` the file's frame count. No-op when:
/// - `total == 0` or `display` has a zero axis (container unreadable; the track has no frame to
///   name either, see `pin_frame_share`);
/// - `kind` is not `AnimatedGif`/`AnimatedApng`/`AnimatedWebP` (HEIF/JXL sequences are held whole by
///   the engine; see `load_animated_heif`, `load_animated_jxl`);
/// - `CURRENT_MEDIA` already holds this kind whole with `frames.len() >= total`;
/// - the run at `display` fits `retained_bytes()` (`total * display.0 * display.1 * 4 <= budget`),
///   so the player holds it whole;
/// - the computed proxy size is zero;
/// - `INDEX` already holds or is reading the same path + version + proxy size + room.
///
/// CONTRACT: a call matching an in-flight walk starts no second walk — this is what keeps a track
/// drag from walking the file per press (see `show_the_frame_of`).
pub(super) fn start(path: &Path, kind: MediaType, total: usize, display: (u32, u32)) {
    if total == 0 || display.0 == 0 || display.1 == 0 {
        return;
    }
    // Only the kinds whose frames are a walk from the file's first frame; HEIF/JXL sequences are held
    // whole by the engine and have no walk to index.
    if !matches!(
        kind,
        MediaType::AnimatedGif | MediaType::AnimatedApng | MediaType::AnimatedWebP
    ) {
        return;
    }

    // Player already holds this file whole: its frames are in hand, so a second run would hold the
    // same picture twice.
    let (held_whole, media_bytes) = match CURRENT_MEDIA.lock() {
        Ok(media) => match media.as_ref() {
            Some(media) => (
                media.media_type == kind && media.is_fully_loaded() && media.frames.len() >= total,
                if media.media_type.is_animation() {
                    media.frames.iter().map(|frame| frame.pixels.len()).sum()
                } else {
                    0
                },
            ),
            None => (false, 0),
        },
        Err(_) => (false, 0),
    };
    if held_whole {
        return;
    }

    // A run that fits the budget is held whole by the player (see `retained_bytes`): a second run
    // here would keep the same frames twice, and a hand's frame is a playhead move on the player's
    // run (see `show_the_frame_of`).
    let budget = retained_bytes();
    if total as u64 * display.0 as u64 * display.1 as u64 * 4 <= budget as u64 {
        return;
    }

    let version = file_version(path);
    let room = index_room(budget, media_bytes);
    let (width, height) = proxy_size_in(total, display, room);
    if width == 0 || height == 0 {
        return;
    }

    // Same path + version + proxy size + room already held or in flight: nothing to start (one walk
    // per pin, never per press; see `show_the_frame_of`).
    if let Ok(index) = INDEX.lock() {
        if let Some(index) = index.as_ref() {
            if index.path == path
                && index.version == version
                && index.width == width
                && index.height == height
                && index.room == room
            {
                return;
            }
        }
    }

    let walk = INDEX_WALK.fetch_add(1, Ordering::AcqRel) + 1;
    let max_frames = max_frames(width, height, room);

    if let Ok(mut index) = INDEX.lock() {
        *index = Some(Index {
            path: path.to_path_buf(),
            version,
            width,
            height,
            room,
            walk,
            max_frames,
            frames: Vec::new(),
        });
        INDEX_HELD_BYTES.store(0, Ordering::Release);
    }

    let path = path.to_path_buf();
    std::thread::spawn(move || {
        // GOTCHA: the walk reads the same file the player is streaming concurrently, and a WebP frame
        // is a full `VP8` decode — at normal priority the walk steals cores from playback's
        // multi-threaded decode and the picture plays slow until the walk ends. Below normal makes the
        // player answer first.
        unsafe {
            let _ = windows::Win32::System::Threading::SetThreadPriority(
                windows::Win32::System::Threading::GetCurrentThread(),
                windows::Win32::System::Threading::THREAD_PRIORITY_BELOW_NORMAL,
            );
        }

        // Publish frames as they arrive, not at EOF: a drag begun just after the pin appears is served
        // by what is already decoded, and a drag during the walk follows it instead of waiting.
        let mut push = |index_in_file: usize, frame: ImageFrame| -> bool {
            if INDEX_WALK.load(Ordering::Acquire) != walk {
                return false;
            }
            let Ok(mut held) = INDEX.lock() else {
                return false;
            };
            let Some(held) = held.as_mut() else {
                return false;
            };
            if held.walk != walk {
                return false;
            }
            if index_in_file >= held.max_frames {
                return false;
            }
            if held.frames.len() <= index_in_file {
                held.frames.resize(index_in_file + 1, None);
            }
            let frame = Arc::new(frame);
            let bytes = frame.pixels.len();
            let previous = held
                .frames
                .get(index_in_file)
                .and_then(Option::as_ref)
                .map(|frame| frame.pixels.len())
                .unwrap_or(0);
            held.frames[index_in_file] = Some(frame);
            if bytes >= previous {
                INDEX_HELD_BYTES.fetch_add(bytes - previous, Ordering::AcqRel);
            } else {
                INDEX_HELD_BYTES.fetch_sub(previous - bytes, Ordering::AcqRel);
            }
            true
        };

        // A decoder panic stops this walk (caught here) instead of unwinding the thread silently;
        // frames pushed before it stay available. GOTCHA: catch_unwind does not undo mutex poisoning,
        // so `push` must not panic while holding `INDEX`.
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| match kind {
            MediaType::AnimatedWebP => walk_animated_webp(&path, (width, height), &mut push),
            MediaType::AnimatedApng => walk_animated_apng(&path, (width, height), &mut push),
            MediaType::AnimatedGif => walk_animated_gif(&path, (width, height), &mut push),
            _ => {}
        }));
    });
}

/// Frame cap for a run at `width` x `height` inside `room` bytes: `room / (width * height * 4)`, min 1.
/// UNIT: frames.
fn max_frames(width: u32, height: u32, room: usize) -> usize {
    let frame_bytes = (width as u64 * height as u64 * 4).max(4);

    (room as u64 / frame_bytes).max(1) as usize
}

/// Proxy size for `total` frames in `retained` bytes: `display` unchanged when
/// `total * display area * 4 <= retained`; otherwise width = floor(display.0 * sqrt(room / frame_bytes))
/// clamped to `>= INDEX_PROXY_MIN_WIDTH`, height kept proportional (floor, min 1).
///
/// GOTCHA: returns `display` whenever the clamped width reaches `display.0` (including any display
/// narrower than `INDEX_PROXY_MIN_WIDTH`), even if that exceeds `retained`.
fn proxy_size_in(total: usize, display: (u32, u32), retained: usize) -> (u32, u32) {
    let frame_bytes = display.0 as u64 * display.1 as u64 * 4;
    let wanted = frame_bytes.saturating_mul(total as u64);
    if wanted <= retained as u64 {
        return display;
    }

    let room = retained as u64 / total.max(1) as u64;
    // Area-based scale keeps the frame's aspect shape.
    let scale = (room as f64 / frame_bytes as f64).sqrt();
    let width = ((display.0 as f64 * scale).floor() as u32).max(INDEX_PROXY_MIN_WIDTH);
    if width >= display.0 {
        return display;
    }
    let height = ((display.1 as u64 * width as u64) / display.0 as u64).max(1) as u32;

    (width, height)
}

/// The held frame of `path` at file index `index`; `None` when not yet decoded, a hole, or another
/// path.
///
/// CONTRACT: may be a scaled proxy (see `proxy_size_in`); callers show it beside the media in
/// `MediaData::shown_for_the_hand`, not as the media's own frame (see `show_the_frame_of`).
pub(super) fn at(path: &Path, index: usize) -> Option<Arc<ImageFrame>> {
    let index_held = INDEX.lock().ok()?;
    let index_held = index_held.as_ref()?;
    if index_held.path != path {
        return None;
    }

    index_held
        .frames
        .get(index)
        .and_then(Option::as_ref)
        .map(Arc::clone)
}

/// The held frame of `path` nearest file index `index`, with its index; ties pick the lower index.
/// Shown while the named frame is not held yet; `None` for another path or an empty run.
pub(super) fn nearest(path: &Path, index: usize) -> Option<(usize, Arc<ImageFrame>)> {
    let index_held = INDEX.lock().ok()?;
    let index_held = index_held.as_ref()?;
    if index_held.path != path {
        return None;
    }

    let (held, frame) = index_held
        .frames
        .iter()
        .enumerate()
        .filter_map(|(at, frame)| frame.as_ref().map(|frame| (at, frame)))
        .map(|(at, frame)| (at.abs_diff(index), at, frame))
        .min_by_key(|(distance, at, _)| (*distance, *at))
        .map(|(_, at, frame)| (at, frame))?;

    Some((held, Arc::clone(frame)))
}

/// Release the held run and cancel any walk in flight (`INDEX_WALK` bump makes its `push` reject
/// further frames); zeroes `INDEX_HELD_BYTES`.
pub(super) fn forget() {
    INDEX_WALK.fetch_add(1, Ordering::AcqRel);
    if let Ok(mut index) = INDEX.lock() {
        *index = None;
    }
    INDEX_HELD_BYTES.store(0, Ordering::Release);
}

/// Walk `path` (GIF) whole, compositing with `GifCanvas` as the player does, handing every decoded
/// frame scaled to `target` to `push` until it returns `false`.
///
/// The cheap kind: one canvas at the file's own size, a patch composite plus one scale per frame.
fn walk_animated_gif(
    path: &Path,
    target: (u32, u32),
    push: &mut dyn FnMut(usize, ImageFrame) -> bool,
) {
    let Ok(file) = File::open(path) else {
        return;
    };
    let mut decoder = DecodeOptions::new();
    decoder.set_color_output(gif::ColorOutput::RGBA);
    let Ok(mut decoder) = decoder.read_info(BufReader::new(file)) else {
        return;
    };

    let (gif_width, gif_height) = (decoder.width() as u32, decoder.height() as u32);
    let Some(mut canvas) = GifCanvas::new(gif_width, gif_height) else {
        return;
    };

    let mut index = 0usize;
    while let Ok(Some(frame)) = decoder.read_next_frame() {
        // Same composite + disposal as the player (see `GifCanvas`), so the frame handed over is what
        // playback draws at this place.
        canvas.composite(frame);
        // GIF delay is centiseconds; UNIT: ms, floored at MIN_ANIMATION_FRAME_DELAY_MS.
        let delay_ms = (frame.delay as u32 * 10).max(MIN_ANIMATION_FRAME_DELAY_MS);
        if let Some(mut img) = decode_gif_frame_to_image(
            canvas.pixels(),
            gif_width,
            gif_height,
            target.0,
            target.1,
            delay_ms,
        ) {
            // Key by the frame's index in the file (not its slot in `frames`); the transport bar reads
            // it via `current_frame_of_file`.
            img.file_index = index;
            if !push(index, img) {
                return;
            }
        }
        canvas.dispose(frame);
        index += 1;
    }
}

/// Walk `path` (APNG) whole via `apng_frames`, handing each frame the `image` crate composites to
/// `push` until it returns `false`.
///
/// No canvas here: APNG frame records carry their own dispose/blend ops and the decoder applies
/// them, so each yield is the full canvas — one pass over the file, not one decode per frame.
fn walk_animated_apng(
    path: &Path,
    target: (u32, u32),
    push: &mut dyn FnMut(usize, ImageFrame) -> bool,
) {
    // apng_frames applies image_decode_limits (max_alloc = decode_budget_bytes()): an over-budget file
    // yields None instead of allocating on the file's word.
    let Some(frames) = apng_frames(path) else {
        return;
    };

    for (index, frame) in frames.enumerate() {
        let Ok(frame) = frame else {
            return;
        };

        let delay_ms = apng_frame_delay_ms(&frame);
        let mut img = decode_apng_frame_to_image(frame.buffer(), target.0, target.1, delay_ms);
        img.file_index = index;
        if !push(index, img) {
            return;
        }
    }
}

/// Walk `path` (animated WebP) whole via libwebp, handing each frame it composites to `push` until
/// it returns `false`.
///
/// Each frame is a full `VP8` image decoded and painted into libwebp's canvas: the walk costs the
/// file's decode times its frame count, and nothing can begin at a frame — the cost the index pays
/// once.
fn walk_animated_webp(
    path: &Path,
    target: (u32, u32),
    push: &mut dyn FnMut(usize, ImageFrame) -> bool,
) {
    let Some(buffer) = read_within_budget(path) else {
        return;
    };
    // Single-threaded: this walk already runs on its own thread below playback priority (see
    // `start`), so libwebp threads would only take cores from the player decoding beside it.
    let options = webp_animation::DecoderOptions {
        use_threads: false,
        color_mode: webp_animation::ColorMode::Bgra,
    };
    let Ok(decoder) = webp_animation::Decoder::new_with_options(buffer.as_slice(), options) else {
        return;
    };
    let (orig_width, orig_height) = decoder.dimensions();
    if orig_width == 0 || orig_height == 0 {
        return;
    }
    if frame_bytes_within_budget(orig_width, orig_height, 4).is_none() {
        return;
    }

    let mut previous_timestamp = 0i32;
    for (index, frame) in decoder.into_iter().enumerate() {
        // UNIT: ms; libwebp frame timestamps are cumulative, so the delay is the delta from the previous.
        let timestamp = frame.timestamp();
        let delay_ms = (timestamp - previous_timestamp).max(0) as u32;
        previous_timestamp = timestamp;

        if let Some(mut img) = decode_webp_animation_frame_to_image(
            frame.data(),
            orig_width,
            orig_height,
            target.0,
            target.1,
            delay_ms,
        ) {
            img.file_index = index;
            if !push(index, img) {
                return;
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Serializes tests touching the process-global `INDEX`/`INDEX_WALK`/`INDEX_HELD_BYTES`: another
    /// test's `forget` would cancel this test's walk and leave its 10 s deadline spinning forever.
    static ONE_TEST: Mutex<()> = Mutex::new(());

    fn one_test_at_a_time() -> MutexGuard<'static, ()> {
        ONE_TEST
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
    }

    fn a_frame(file_index: usize, side: u32) -> ImageFrame {
        let mut frame = ImageFrame::new(vec![0u8; (side * side * 4) as usize], side, side, 100);
        frame.file_index = file_index;
        frame
    }

    fn hold(path: &Path, room: usize, frames: &[(usize, u32)]) {
        let (width, height) = (320, 240);
        let mut index = INDEX.lock().expect("the index's lock");
        let mut frames_held = Vec::new();
        for (at, side) in frames {
            if frames_held.len() <= *at {
                frames_held.resize(*at + 1, None);
            }
            frames_held[*at] = Some(Arc::new(a_frame(*at, *side)));
        }
        let held_bytes: usize = frames_held
            .iter()
            .flatten()
            .map(|frame| frame.pixels.len())
            .sum();
        *index = Some(Index {
            path: path.to_path_buf(),
            version: file_version(path),
            width,
            height,
            room,
            walk: INDEX_WALK.fetch_add(1, Ordering::AcqRel) + 1,
            max_frames: max_frames(width, height, room),
            frames: frames_held,
        });
        INDEX_HELD_BYTES.store(held_bytes, Ordering::Release);
    }

    fn a_file() -> PathBuf {
        let path = std::env::temp_dir()
            .join("pin-index-tests")
            .join("run.webp");
        std::fs::create_dir_all(path.parent().expect("a folder")).expect("a fixture folder");
        std::fs::write(&path, b"RIFF").expect("a fixture file");
        path
    }

    /// CONTRACT: `index_room(b, media) = b - min(media, b / 2)`: player bytes come off the index room,
    /// and a near-full player run still leaves the index half the budget.
    #[test]
    fn the_shared_budget_is_split_between_the_player_and_the_index() {
        let budget = 512 * 1024 * 1024;

        assert_eq!(index_room(budget, 0), budget);
        assert_eq!(
            index_room(budget, budget / 8),
            budget - budget / 8,
            "what the player holds is left out of the index's room"
        );
        assert_eq!(
            index_room(budget, budget),
            budget / 2,
            "and a player run near the roof leaves the index half the budget"
        );
        assert_eq!(index_room(budget, budget * 2), budget / 2);
        assert_eq!(
            index_room(budget, budget / 2) + budget / 2,
            budget,
            "what both hold together stays inside the one figure"
        );
    }

    /// CONTRACT: `MediaData::retained_room` for a pinned animation = budget - `held_bytes()`;
    /// `forget()` returns the whole budget to the player.
    #[test]
    fn the_players_room_leaves_out_what_the_index_holds() {
        let _one = one_test_at_a_time();
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let previous_pin = take_pin_for_a_test();
        let path = a_file();
        let mut pin = PinnedPreview::for_test();
        pin.path = path.clone();
        stand_pin(Some(pin));

        let budget = retained_bytes();
        let media = static_image_media(Arc::new(a_frame(0, 2)), MediaType::AnimatedWebP);
        forget();
        assert_eq!(
            media.retained_room(),
            budget,
            "with no index the player's run has the whole budget"
        );

        let held = budget / 4;
        INDEX_HELD_BYTES.store(held, Ordering::Release);
        assert_eq!(
            media.retained_room(),
            budget - held,
            "and what the index holds is left out of it"
        );

        forget();
        assert_eq!(media.retained_room(), budget);
        assert_eq!(held_bytes(), 0, "and giving the index back frees its share");
        stand_pin(previous_pin);
    }

    /// CONTRACT: a held run's frame bytes are counted in `INDEX_HELD_BYTES`; `forget()` zeroes it.
    #[test]
    fn the_bytes_of_a_held_run_are_counted_and_given_back() {
        let _one = one_test_at_a_time();
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        forget();
        let path = a_file();
        hold(&path, retained_bytes(), &[(0, 4), (1, 4)]);
        assert_eq!(held_bytes(), 2 * 4 * 4 * 4);

        forget();
        assert_eq!(held_bytes(), 0);
    }

    /// CONTRACT: `at` answers by file index once read (`None` for an unread place or another path);
    /// `nearest` answers the nearest held place instead of walking.
    #[test]
    fn a_frame_of_the_run_is_answered_at_once_and_a_frame_it_does_not_hold_is_answered_nearest() {
        let _one = one_test_at_a_time();
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        forget();
        let path = a_file();
        hold(&path, retained_bytes(), &[(3, 320), (4, 320), (5, 320)]);

        let frame = at(&path, 4).expect("a frame of the run");
        assert_eq!(frame.file_index, 4, "the place in the file is the key");
        assert!(at(&path, 99).is_none(), "one not read yet is nothing yet");

        let (index, frame) = nearest(&path, 8).expect("the nearest frame held");
        assert_eq!((index, frame.file_index), (5, 5), "the nearest of the run");

        // A run is held for one file and one size: another file is another run.
        let elsewhere = path.with_file_name("other.webp");
        std::fs::write(&elsewhere, b"RIFF").expect("a fixture file");
        assert!(at(&elsewhere, 4).is_none(), "a run belongs to one file");
        forget();
    }

    /// CONTRACT: the walk reads the file's frames in play order and stamps each with its file index
    /// (`file_index`) at the requested display size; nothing exists past the last frame.
    #[test]
    fn a_run_is_read_off_the_file_with_a_frame_for_every_place_in_it() {
        let _one = one_test_at_a_time();
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let folder = std::env::temp_dir().join("pin-index-walk-tests");
        std::fs::create_dir_all(&folder).expect("a fixture folder");
        let path = folder.join("run.webp");

        // A three-frame animation written by libwebp, which is the same library that reads it.
        let dimensions = (32u32, 24u32);
        let mut encoder = webp_animation::Encoder::new(dimensions).expect("an encoder");
        for (index, shade) in [0u8, 90, 200].into_iter().enumerate() {
            let pixels: Vec<u8> = [shade, shade, shade, 255]
                .into_iter()
                .cycle()
                .take((dimensions.0 * dimensions.1 * 4) as usize)
                .collect();
            encoder
                .add_frame(&pixels, index as i32 * 100)
                .expect("a frame");
        }
        let bytes = encoder.finalize(300).expect("an animation");
        std::fs::write(&path, bytes.as_ref()).expect("a fixture file");

        // `total = 200_000` makes `start`'s budget check treat the run as too big for the player to
        // hold whole, so the index walk is owed; the fixture itself has the 3 frames walked.
        forget();
        start(&path, MediaType::AnimatedWebP, 200_000, dimensions);

        // The walk runs on a background thread; poll for the condition with a deadline, not a sleep.
        let deadline = Instant::now() + Duration::from_secs(10);
        while Instant::now() < deadline {
            if (0..3).all(|index| at(&path, index).is_some()) {
                break;
            }
            std::thread::sleep(Duration::from_millis(5));
        }

        for index in 0..3 {
            let frame = at(&path, index).unwrap_or_else(|| panic!("frame {index} of the run"));
            assert_eq!(
                frame.file_index, index,
                "and it says where it is in the file"
            );
            assert_eq!(
                (frame.width, frame.height),
                dimensions,
                "at the size asked for"
            );
        }
        assert!(at(&path, 3).is_none(), "and nothing past the last frame");
        forget();
    }

    /// CONTRACT: `proxy_size_in` keeps `display` when the whole run fits, scales down (aspect kept,
    /// one frame inside its room) when it does not, and floors width at `INDEX_PROXY_MIN_WIDTH`.
    #[test]
    fn a_run_is_held_at_the_pin_own_size_while_it_fits_and_scaled_down_when_it_does_not() {
        let _one = one_test_at_a_time();
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let display = (320, 240);
        let frame_bytes = 320u64 * 240 * 4;
        let retained = retained_bytes();
        let fits = (retained as u64 / frame_bytes) as usize;

        assert_eq!(
            proxy_size_in(fits, display, retained),
            display,
            "a run that fits the budget is held exactly"
        );
        assert_eq!(
            proxy_size_in(1, display, retained),
            display,
            "and so is a file of one frame"
        );

        let (width, height) = proxy_size_in(fits + 1, display, retained);
        assert!(
            width < display.0 && height < display.1,
            "and one that does not is scaled down"
        );
        assert_eq!(
            (width as u64 * height as u64) as f64 / (display.0 as u64 * display.1 as u64) as f64,
            (width as f64 / display.0 as f64) * (height as f64 / display.1 as f64),
            "a proxy keeps the frame's own shape"
        );
        assert!(
            width as u64 * height as u64 * 4 <= retained as u64 / (fits as u64 + 1),
            "and one frame of it is inside its own room in the budget"
        );

        // The narrowest a proxy is drawn at is the floor under it, whatever the file holds.
        let (width, _) = proxy_size_in(usize::MAX, display, retained);
        assert_eq!(width, INDEX_PROXY_MIN_WIDTH);
    }

    /// One pixel (x, y) of a frame this module holds; UNIT: BGRA, the order every preview frame uses
    /// (see `rgba_to_bgra`).
    fn pixel_of(frame: &ImageFrame, x: u32, y: u32) -> [u8; 4] {
        let at = ((y * frame.width + x) * 4) as usize;

        frame.pixels[at..at + 4].try_into().expect("four bytes")
    }

    /// RGBA `colour` converted to the BGRA order frames hold (see `rgba_to_bgra`).
    fn bgra_of(colour: [u8; 4]) -> [u8; 4] {
        let converted = rgba_to_bgra(&colour);

        [converted[0], converted[1], converted[2], converted[3]]
    }

    /// 4x4 GIF: frame 0 is white and disposes to `Background`; frame 1 paints blue at (3, 3).
    ///
    /// After disposal frame 1's canvas is transparent at (0, 0): a walk that ignored disposal would
    /// leave frame 0's white there (the trail this test catches).
    fn a_gif_whose_first_frame_disposes_of_itself(path: &Path) {
        // Black, white, red and blue, as GIF colour indices 0 to 3.
        let palette = [0, 0, 0, 255, 255, 255, 255, 0, 0, 0, 0, 255];

        let mut bytes = Vec::new();
        {
            let mut encoder = gif::Encoder::new(&mut bytes, 4, 4, &palette).expect("a GIF encoder");
            encoder
                .write_frame(&gif::Frame {
                    width: 4,
                    height: 4,
                    delay: 10,
                    dispose: gif::DisposalMethod::Background,
                    buffer: std::borrow::Cow::Owned(vec![1; 16]),
                    ..gif::Frame::default()
                })
                .expect("a written frame");
            encoder
                .write_frame(&gif::Frame {
                    left: 3,
                    top: 3,
                    width: 1,
                    height: 1,
                    delay: 10,
                    buffer: std::borrow::Cow::Owned(vec![3]),
                    ..gif::Frame::default()
                })
                .expect("a written frame");
        }

        std::fs::write(path, bytes).expect("a written GIF");
    }

    /// CONTRACT: a GIF walk composites and disposes like the player: frame 1 is the picture the file
    /// draws there, not every earlier frame painted underneath.
    #[test]
    fn a_walk_of_a_gif_hands_over_the_canvas_the_file_itself_leaves() {
        let _one = one_test_at_a_time();
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        forget();
        let folder = std::env::temp_dir().join("pin-index-gif-tests");
        std::fs::create_dir_all(&folder).expect("a fixture folder");
        let path = folder.join("disposed.gif");
        a_gif_whose_first_frame_disposes_of_itself(&path);

        // A count no budget can hold whole makes the index walk owed (see `start`).
        start(&path, MediaType::AnimatedGif, 100_000_000, (4, 4));

        let deadline = Instant::now() + Duration::from_secs(10);
        while Instant::now() < deadline && at(&path, 1).is_none() {
            std::thread::sleep(Duration::from_millis(5));
        }

        let first = at(&path, 0).expect("the file's first frame");
        assert_eq!(first.file_index, 0, "the place in the file is the key");
        assert_eq!(
            pixel_of(&first, 0, 0),
            bgra_of([255, 255, 255, 255]),
            "the first frame's own white"
        );

        let second = at(&path, 1).expect("the file's second frame");
        assert_eq!(second.file_index, 1);
        assert_eq!(
            pixel_of(&second, 0, 0),
            [0, 0, 0, 0],
            "transparent where the frame before disposed of itself, rather than that frame's white"
        );
        assert_eq!(
            pixel_of(&second, 3, 3),
            bgra_of([0, 0, 255, 255]),
            "and the corner it painted, which the canvas took in its own colour"
        );

        forget();
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// Append one PNG chunk: length, type, body, CRC32 of type+body (big-endian fields).
    fn push_png_chunk(bytes: &mut Vec<u8>, kind: [u8; 4], body: &[u8]) {
        bytes.extend_from_slice(&(body.len() as u32).to_be_bytes());
        bytes.extend_from_slice(&kind);
        bytes.extend_from_slice(body);
        bytes.extend_from_slice(&crc32(&[&kind, body].concat()).to_be_bytes());
    }

    /// PNG chunk CRC32: table-less bit-at-a-time, standard reflected polynomial `0xEDB8_8320`.
    fn crc32(bytes: &[u8]) -> u32 {
        let mut crc = 0xFFFF_FFFFu32;
        for byte in bytes {
            crc ^= *byte as u32;
            for _ in 0..8 {
                crc = if crc & 1 != 0 {
                    (crc >> 1) ^ 0xEDB8_8320
                } else {
                    crc >> 1
                };
            }
        }
        !crc
    }

    /// zlib Adler-32 trailer over the uncompressed bytes.
    fn adler32(bytes: &[u8]) -> u32 {
        let (mut a, mut b) = (1u32, 0u32);
        for byte in bytes {
            a = (a + u32::from(*byte)) % 65521;
            b = (b + a) % 65521;
        }

        (b << 16) | a
    }

    /// One APNG frame's zlib stream (`IDAT`/`fdAT` payload): `side` rows, each a `None` filter byte +
    /// `side` RGBA pixels, as one stored block (zlib header + raw length/nlen + Adler-32); no deflater
    /// needed for a few-byte fixture.
    fn a_stored_stream(side: u32, colour: [u8; 4]) -> Vec<u8> {
        let mut raw = Vec::new();
        for _ in 0..side {
            raw.push(0);
            raw.extend(colour.iter().copied().cycle().take(side as usize * 4));
        }

        let mut stream = vec![0x78, 0x01, 0x01];
        stream.extend_from_slice(&(raw.len() as u16).to_le_bytes());
        stream.extend_from_slice(&(!(raw.len() as u16)).to_le_bytes());
        stream.extend_from_slice(&raw);
        stream.extend_from_slice(&adler32(&raw).to_be_bytes());

        stream
    }

    /// Writes a `side` x `side` APNG with one frame per colour (chunks: IHDR, acTL, fcTL per frame,
    /// first frame in IDAT, rest in fdAT, IEND). Each frame is full-canvas, 1/10 s, dispose none,
    /// blend source; the same `image` APNG decoder serves both the player and this walk.
    fn an_apng(path: &Path, side: u32, colours: &[[u8; 4]]) {
        let mut bytes = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];

        let mut header = Vec::new();
        header.extend_from_slice(&side.to_be_bytes());
        header.extend_from_slice(&side.to_be_bytes());
        // Eight bits a channel, colour type six (RGBA), no interlacing.
        header.extend_from_slice(&[8, 6, 0, 0, 0]);
        push_png_chunk(&mut bytes, *b"IHDR", &header);

        let mut control = Vec::new();
        control.extend_from_slice(&(colours.len() as u32).to_be_bytes());
        control.extend_from_slice(&0u32.to_be_bytes());
        push_png_chunk(&mut bytes, *b"acTL", &control);

        let mut sequence = 0u32;
        for (index, colour) in colours.iter().enumerate() {
            let stream = a_stored_stream(side, *colour);

            let mut frame = Vec::new();
            frame.extend_from_slice(&sequence.to_be_bytes());
            sequence += 1;
            frame.extend_from_slice(&side.to_be_bytes());
            frame.extend_from_slice(&side.to_be_bytes());
            // The frame covers the whole canvas, and is held for a tenth of a second.
            frame.extend_from_slice(&0u32.to_be_bytes());
            frame.extend_from_slice(&0u32.to_be_bytes());
            frame.extend_from_slice(&1u16.to_be_bytes());
            frame.extend_from_slice(&10u16.to_be_bytes());
            // Dispose of nothing, and replace what is under it.
            frame.push(0);
            frame.push(0);
            push_png_chunk(&mut bytes, *b"fcTL", &frame);

            if index == 0 {
                // The first frame is the file's own `IDAT`: the picture the still path would draw.
                push_png_chunk(&mut bytes, *b"IDAT", &stream);
            } else {
                let mut data = Vec::new();
                data.extend_from_slice(&sequence.to_be_bytes());
                sequence += 1;
                data.extend_from_slice(&stream);
                push_png_chunk(&mut bytes, *b"fdAT", &data);
            }
        }

        push_png_chunk(&mut bytes, *b"IEND", &[]);
        std::fs::write(path, bytes).expect("a written APNG");
    }

    /// CONTRACT: APNG is indexed like GIF/WebP — one held frame per file index at the requested size,
    /// `at` serves it directly, `nearest` serves the closest held frame past the run.
    #[test]
    fn an_apng_is_held_frame_by_frame_and_served_by_its_place_in_the_file() {
        let _one = one_test_at_a_time();
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        forget();
        let folder = std::env::temp_dir().join("pin-index-apng-tests");
        std::fs::create_dir_all(&folder).expect("a fixture folder");
        let path = folder.join("run.png");
        let colours = [[255, 0, 0, 255], [0, 255, 0, 255], [0, 0, 255, 255]];
        an_apng(&path, 4, &colours);

        assert!(
            is_an_indexed_picture(Some(MediaType::AnimatedApng)),
            "the kind is one an index is built for"
        );

        // A count no budget can hold whole makes the index walk owed (see `start`).
        start(&path, MediaType::AnimatedApng, 100_000_000, (4, 4));

        let deadline = Instant::now() + Duration::from_secs(10);
        while Instant::now() < deadline && (0..3).any(|index| at(&path, index).is_none()) {
            std::thread::sleep(Duration::from_millis(5));
        }

        for (index, colour) in colours.iter().enumerate() {
            let frame = at(&path, index).unwrap_or_else(|| panic!("frame {index} of the run"));
            assert_eq!(frame.file_index, index, "it says where it is in the file");
            assert_eq!(
                (frame.width, frame.height),
                (4, 4),
                "at the size the pin draws the picture at"
            );
            assert_eq!(
                pixel_of(&frame, 0, 0),
                bgra_of(*colour),
                "and it is that frame's own picture"
            );
        }
        assert!(at(&path, 3).is_none(), "and nothing past the last frame");
        assert_eq!(
            nearest(&path, 99).map(|(held, _)| held),
            Some(2),
            "a place past the run is served the nearest frame held"
        );

        forget();
        let _ = std::fs::remove_dir_all(&folder);
    }
}
