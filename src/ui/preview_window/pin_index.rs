//! Every frame of a picture that plays, decoded once at one size and held, so that a hand on its
//! track is shown whatever frame it names at once rather than walked to it.
//!
//! A GIF's frames and an animated WebP's are delta-coded and carry no frame index, so a decode of
//! frame *n* is a decode of every frame before it (see `animation_frames`). Shown on a drag, that
//! is a walk per column of the track: a few milliseconds for a GIF, whose frames are patches
//! composited into a canvas that is scaled once, and tens of them for a WebP, whose every frame is
//! a `VP8` image decoded whole and copied out of libwebp. What makes micro-seeking feel wrong is
//! therefore the file, not the seek: going back four frames costs the walk to the beginning again.
//!
//! So the run is read once, in the background, and every frame of it is kept — at the size the
//! pin draws at when that fits the room `Performance → Memory → Animated Image` names, and
//! the largest size that does when it does not. The frames are what is *kept*, so the walk this
//! file needs is paid once per pin rather than once per press, and a hand that goes back and forth
//! reads frames of memory both ways.
//!
//! **It is a fallback for the runs the pin cannot hold whole, and nothing else.** A pinned picture's
//! own run is held up to the same budget (see `retained_room`), so a run that fits it is decoded
//! once by the player and every frame of it stays in hand — a second run of the same frames would be
//! the same picture held twice, and a frame a hand named is already a playhead put down on the
//! player's own run (see `show_the_frame_of`).
//!
//! **The walk is started once per pin and never per press.** A run already in hand for the file on
//! screen and the size the pin draws at is the run a press reads, and a start for it answers
//! nothing; so a drag across a long picture asks for no decode of its own at all, and the memory it
//! costs is the run and nothing else.
//! It is deliberately only the three kinds whose walks are a decode of the whole file: a GIF's
//! frames, an APNG's and an animated WebP's are all decoded by walking the file from its first
//! frame, so a hand that names a place near the end of one is a walk to it; a HEIF or a JXL
//! sequence is held whole by the engine in the first place (see `load_animated_heif` and
//! `load_animated_jxl`).
//!
//! **A frame of a smaller size is a frame that is drawn scaled up**, so it is the shape of the
//! picture that is true rather than its detail, which is what a hand reading where in the file it
//! is wants: a run this file holds is a run too long for the player to keep, so its frames are the
//! picture until the player's own run reaches that place.
//!
//! **And nothing is read for a picture the player already holds whole.** A short animation is
//! decoded from start to finish by the player itself and every frame of it stays in hand, so a
//! frame a hand names is already a playhead put down on that run (see `show_the_frame_of`) — a
//! second run of the same frames would be the same picture held twice.

use super::*;

/// How much of a picture's run is held at once, which is what decides whether the frames are the
/// pin's own size or a size that fits: a file of a few hundred frames at a thumbnail's box is held
/// whole and exactly, and one of a few thousand is held whole and small.
///
/// It is the `Performance → Memory → Animated Image` setting rather than a constant: the run
/// is what a hand on a picture's track is shown a frame of, so how sharp a dragged picture is, is
/// a question a machine with less memory to spare answers for itself (see
/// `animated_webp_budget_bytes`).
pub(super) fn retained_bytes() -> usize {
    crate::config::config::animated_webp_budget_bytes()
}

/// The narrowest a proxy frame is drawn at: below this a frame is a smear rather than a place in
/// the file. A run that would be drawn smaller is the frames from the beginning that fit at this
/// width instead — the run is cut rather than made unreadable, and the frames it holds are the ones
/// a hand starts from.
const INDEX_PROXY_MIN_WIDTH: u32 = 96;

/// A held run of one file at one size.
struct Index {
    path: PathBuf,
    version: FileVersion,
    /// The size the frames are held at, which is the size a box change asks for again: a picture
    /// laid out at another box is a run at another size, and the frames of the old one are frames
    /// the window is no longer drawn at.
    width: u32,
    height: u32,
    /// The walk that is filling this run, which is what says whether a frame arriving belongs in
    /// it: a box change asks for the same file at another size, and a frame of the size it was is a
    /// frame of a run nobody holds any more.
    walk: u64,
    /// The room the run was read into, which is what the setting said when it was asked for: a run
    /// read into one room is not the run a smaller one would have held, so a changed setting is a
    /// run to read again.
    room: usize,
    /// How many frames the run may hold, which is the budget divided by the size of one frame of
    /// it: a file of a few thousand frames is read as far as the budget reaches rather than to the
    /// end of it, so that an index of one picture never becomes the reason the app is using memory.
    max_frames: usize,
    /// The frames in hand, by the place they are in the file. A frame the walk has not reached is
    /// nothing yet, and a frame that could not be decoded keeps its hole.
    frames: Vec<Option<Arc<ImageFrame>>>,
}

static INDEX: Lazy<Mutex<Option<Index>>> = Lazy::new(|| Mutex::new(None));

/// Which walk is the current one. A new pin, or a take-down, is a walk that is no longer wanted,
/// and its thread stops where it stands on its next frame rather than filling a run nobody asked
/// for (see `start` and `forget`).
static INDEX_WALK: AtomicU64 = AtomicU64::new(0);

/// How many bytes the run the index holds is costing, so the player's own run can be held to what
/// is left of the one `animated_webp_budget_mb` figure the two share (see
/// `MediaData::retained_room`).
static INDEX_HELD_BYTES: AtomicUsize = AtomicUsize::new(0);

/// The bytes the index's held run is costing, which the player's own run leaves out of the one
/// budget the two share (see `MediaData::retained_room`).
pub(super) fn held_bytes() -> usize {
    INDEX_HELD_BYTES.load(Ordering::Acquire)
}

/// The room a new index walk may hold: the budget less what the player's own run is holding,
/// while the player is held to at most half the budget whenever it is the index's turn to fill.
///
/// The player gives frames back down to `budget - index held` as the index fills (see
/// `MediaData::retained_room`), so the two together stay inside the one figure. Clamping the
/// player's share at half keeps a run already near the roof from leaving a drag no room for an
/// index at all. A run the player is not holding leaves the whole budget to the index, and an
/// index that stops early leaves the rest to the player.
fn index_room(budget: usize, media_bytes: usize) -> usize {
    budget.saturating_sub(media_bytes.min(budget / 2))
}

/// Read the picture at `path` once, in the background, and hold every frame of it.
///
/// `display` is the size the pin draws the picture at, which is the size the run is held at where
/// the budget allows it. `total` is how many frames the file has, which is what says whether the
/// whole of it fits — a file whose container the walk could not read has no run to hold, and its
/// track has no frames a hand could name either (see `pin_frame_share`).
///
/// Nothing is held for a picture whose kind needs no index (see the module documentation), and a
/// second call for the same file and size answers nothing at all: what is already being read is
/// what was going to be read.
pub(super) fn start(path: &Path, kind: MediaType, total: usize, display: (u32, u32)) {
    if total == 0 || display.0 == 0 || display.1 == 0 {
        return;
    }
    // The kinds whose frames are a walk from the file's first frame, and nothing else: a HEIF or a
    // JXL sequence is held whole by the engine and has no walk of its own to index.
    if !matches!(
        kind,
        MediaType::AnimatedGif | MediaType::AnimatedApng | MediaType::AnimatedWebP
    ) {
        return;
    }

    // **A picture the media already holds whole is a picture with nothing to index** (see the
    // module documentation): its frames are in hand, and a second run of them would be the same
    // picture held twice.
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

    // **And a run that fits the budget is one the player will hold whole**, decoded once as it
    // plays: this file's own walk would be the same frames kept a second time (see `retained_bytes`).
    // A frame a hand names is a playhead put down on the run the player has by the time it has
    // reached that place, which is the answer a hand on the track wants anyway.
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

    // What is already being read is what was going to be read: a second ask for the same file at
    // the same size and the same room is a walk already on its way, and one for a run already in
    // hand is nothing asked for at all. That is the whole of what keeps a drag from walking the
    // file per press (see `show_the_frame_of`).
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
        // **The walk is a fallback an index is only owed for, and it must not outrun the picture.**
        // It reads the same file the player is streaming at the same time, and a frame of a WebP is a
        // whole `VP8` image decoded — so a walk at the picture's own priority takes the cores the
        // playback's multi-threaded decode is using and the picture plays slow until the walk is done.
        // Below normal, the player is answered first and the index is filled in behind it.
        unsafe {
            let _ = windows::Win32::System::Threading::SetThreadPriority(
                windows::Win32::System::Threading::GetCurrentThread(),
                windows::Win32::System::Threading::THREAD_PRIORITY_BELOW_NORMAL,
            );
        }

        // Every frame the walk answers is pushed as it arrives rather than at the end of the file:
        // a hand that starts dragging a moment after the pin came up is already served by the
        // frames that have been read, and one that drags while the rest is still being read follows
        // the walk instead of waiting for it.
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

        // A decoder that panics on a file it cannot read is a walk that stops where it stood
        // rather than a thread that takes the index's lock down with it: every frame it answered
        // before the panic is a frame a hand can still be shown.
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| match kind {
            MediaType::AnimatedWebP => walk_animated_webp(&path, (width, height), &mut push),
            MediaType::AnimatedApng => walk_animated_apng(&path, (width, height), &mut push),
            MediaType::AnimatedGif => walk_animated_gif(&path, (width, height), &mut push),
            _ => {}
        }));
    });
}

/// How many frames of a run held at `width` by `height` fit `room`, and never none.
fn max_frames(width: u32, height: u32, room: usize) -> usize {
    let frame_bytes = (width as u64 * height as u64 * 4).max(4);

    (room as u64 / frame_bytes).max(1) as usize
}

/// The size a run of `total` frames is held at in `retained` bytes: the pin's own where that
/// fits, and the largest that does where it does not.
fn proxy_size_in(total: usize, display: (u32, u32), retained: usize) -> (u32, u32) {
    let frame_bytes = display.0 as u64 * display.1 as u64 * 4;
    let wanted = frame_bytes.saturating_mul(total as u64);
    if wanted <= retained as u64 {
        return display;
    }

    let room = retained as u64 / total.max(1) as u64;
    // The scale that keeps the frame's own shape inside the room, taken from its area.
    let scale = (room as f64 / frame_bytes as f64).sqrt();
    let width = ((display.0 as f64 * scale).floor() as u32).max(INDEX_PROXY_MIN_WIDTH);
    if width >= display.0 {
        return display;
    }
    let height = ((display.1 as u64 * width as u64) / display.0 as u64).max(1) as u32;

    (width, height)
}

/// The frame of `path` at `index`, with whether it is the size the pin draws at: a frame that is
/// not is worth showing at once and still owes the decode of the real one (see
/// `show_the_frame_of_the_file`).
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

/// The frame of `path` nearest `index` that is held, which is what a hand is shown while the frame
/// it named is being read.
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

/// Give a held run back, and stop the walk that is still filling it: what is held belongs to the
/// file that was on screen when it was asked for.
pub(super) fn forget() {
    INDEX_WALK.fetch_add(1, Ordering::AcqRel);
    if let Ok(mut index) = INDEX.lock() {
        *index = None;
    }
    INDEX_HELD_BYTES.store(0, Ordering::Release);
}

/// Read a GIF whole, compositing its frames the way the player does, and hand each one over at
/// `target`.
///
/// The canvas is the file's own and is filled once per frame, so what each frame costs is the
/// patch of it the file draws plus one scale — which is the reason a GIF is the cheap half of this
/// module's work, and the reason its frames are already most of what a scrub wants.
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
        // The same composite and the same disposal the player runs per frame, so a frame this walk
        // hands over is the frame a play of the file would have drawn there (see `GifCanvas`).
        canvas.composite(frame);
        let delay_ms = (frame.delay as u32 * 10).max(MIN_ANIMATION_FRAME_DELAY_MS);
        if let Some(mut img) = decode_gif_frame_to_image(
            canvas.pixels(),
            gif_width,
            gif_height,
            target.0,
            target.1,
            delay_ms,
        ) {
            // The place in the file travels with the frame, the way it does in every other run of
            // one: what the bar says the picture is on is read of it (see `current_frame_of_file`).
            img.file_index = index;
            if !push(index, img) {
                return;
            }
        }
        canvas.dispose(frame);
        index += 1;
    }
}

/// Read an animated PNG whole, handing over every frame the `image` crate composites.
///
/// There is no canvas to keep here: an APNG's frame records carry their own dispose and blend
/// operations and the decoder applies them, so every frame arrives as the full canvas it is shown
/// as — what a frame costs is its own decode, which is why the walk is one pass of the file rather
/// than one decode per frame of the run.
fn walk_animated_apng(
    path: &Path,
    target: (u32, u32),
    push: &mut dyn FnMut(usize, ImageFrame) -> bool,
) {
    // The decoder is opened under the decode budget every reader is handed (see `apng_frames`), so
    // a file whose frames would not fit it is answered with nothing rather than by this side
    // allocating on the file's word.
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

/// Read an animated WebP whole, handing over every frame libwebp composites.
///
/// Each frame here is a `VP8` image decoded whole and painted into the canvas libwebp keeps, so
/// what the walk costs is the file's own decode times the number of frames it holds — which is the
/// cost an index is the only way out of, since nothing can begin at a frame.
fn walk_animated_webp(
    path: &Path,
    target: (u32, u32),
    push: &mut dyn FnMut(usize, ImageFrame) -> bool,
) {
    let Some(buffer) = read_within_budget(path) else {
        return;
    };
    // One thread: the walk is already on a thread of its own and below the picture's priority, so
    // libwebp's own threads here would only be cores taken from the playback decoding beside it (see
    // `start`).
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

    /// The index is one per process, so the tests that hold runs and the one that reads a file off
    /// a thread of its own share it: a walk put down by another test's `forget` is a walk this one
    /// is waiting on for ever. One test at a time is what a state of this shape needs.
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

    /// **The shared budget is split between the player's run and the index**: what the player holds
    /// is taken off the index's room, while a player holding more than half the budget is brought
    /// down to half as the index fills, so a drag always has room.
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

    /// **The player's room leaves out what the index is holding**, so one budget covers both runs
    /// and an index given back returns the room to the player.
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

    /// **The bytes a held index run costs are counted and given back**: a run's frames are its
    /// share of the shared budget, and forgetting it releases the share.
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

    /// **Every frame of the run is a frame a hand can be shown at once**, which is the whole of
    /// what the index is for: a frame that has been read is answered for by its place in the file,
    /// and one that has not is answered by the nearest that has rather than by a walk.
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

    /// **A run is read off the file's own frames, in the order they play, each frame carrying the
    /// place it has in the file** — which is what says that the frame a hand named is the frame it
    /// got, and what the bar is drawn on while the picture is standing there.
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

        // A count no budget could hold whole, which is what makes the file's own walk owed (see
        // `start`): the fixture holds three frames because the three are what is being walked, and
        // what the count decides here is only that the player will not be holding them itself.
        forget();
        start(&path, MediaType::AnimatedWebP, 200_000, dimensions);

        // The walk runs on a thread of its own, so the wait is on the condition rather than on a
        // stretch of time (see the terminal rules this app is developed under).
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

    /// **A run is held at the pin's own size while that fits its budget, and at the largest that
    /// does when it does not** — and a run too long for even its narrowest is held at the narrowest,
    /// so that a hand is still shown where in the file it is.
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

    /// One pixel of a frame this module holds, which is BGRA: the order every picture of this app
    /// is composed in (see `rgba_to_bgra`).
    fn pixel_of(frame: &ImageFrame, x: u32, y: u32) -> [u8; 4] {
        let at = ((y * frame.width + x) * 4) as usize;

        frame.pixels[at..at + 4].try_into().expect("four bytes")
    }

    /// The same colour as a frame of this app holds it.
    fn bgra_of(colour: [u8; 4]) -> [u8; 4] {
        let converted = rgba_to_bgra(&colour);

        [converted[0], converted[1], converted[2], converted[3]]
    }

    /// A four-by-four GIF whose first frame asks for the background back after it has been shown,
    /// and whose second frame paints one pixel of its bottom corner.
    ///
    /// The canvas the second frame is shown as is therefore transparent at its top-left corner: a
    /// walk that ignored the first frame's disposal composes that frame over the first's white and
    /// hands over a white pixel there, which is exactly the trail this test is for.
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

    /// **The run this module holds for a GIF is the file's own frames, disposed of the way the
    /// player disposes of them** — a frame handed over is the picture the file draws at that place,
    /// not that picture with every frame before it painted on top of it.
    #[test]
    fn a_walk_of_a_gif_hands_over_the_canvas_the_file_itself_leaves() {
        let _one = one_test_at_a_time();
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        forget();
        let folder = std::env::temp_dir().join("pin-index-gif-tests");
        std::fs::create_dir_all(&folder).expect("a fixture folder");
        let path = folder.join("disposed.gif");
        a_gif_whose_first_frame_disposes_of_itself(&path);

        // A count no budget could hold whole, which is what makes the file's own walk owed (see
        // `start`).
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

    /// One chunk of a PNG: its body's length, its type, its body, and the CRC of the type and the
    /// body together, which is the whole of the container.
    fn push_png_chunk(bytes: &mut Vec<u8>, kind: [u8; 4], body: &[u8]) {
        bytes.extend_from_slice(&(body.len() as u32).to_be_bytes());
        bytes.extend_from_slice(&kind);
        bytes.extend_from_slice(body);
        bytes.extend_from_slice(&crc32(&[&kind, body].concat()).to_be_bytes());
    }

    /// The CRC every PNG chunk is checked with: a table-less, bit-at-a-time take on the standard
    /// polynomial, which is all a test fixture needs.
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

    /// The check a zlib stream ends with, over the bytes it carried.
    fn adler32(bytes: &[u8]) -> u32 {
        let (mut a, mut b) = (1u32, 0u32);
        for byte in bytes {
            a = (a + u32::from(*byte)) % 65521;
            b = (b + a) % 65521;
        }

        (b << 16) | a
    }

    /// One frame of an APNG as the zlib stream its `IDAT` or `fdAT` carries: the picture's rows,
    /// each behind a `None` filter, stored rather than deflated — a decoder reads a stored block
    /// exactly as it reads an encoder's output, and a fixture of a few bytes needs no deflater.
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

    /// An APNG of `side` by `side` holding one frame per colour, written chunk by chunk: a real
    /// file whose frame records the `image` crate's own APNG decoder composites — the reader both
    /// the player and this walk use.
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

    /// **An APNG is a picture an index is built for, like a GIF or an animated WebP**: its frames
    /// are a walk from the file's first one, so the run held here is one frame per place in the
    /// file and a hand that names a place is served that frame rather than the walk to it.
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

        // A count no budget could hold whole, which is what makes the file's own walk owed (see
        // `start`).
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
