//! Film subtitle extraction cache: each film's embedded subtitle tracks and attached fonts are
//! copied out once into a per-film folder that probe/launch read instead of streaming the film.
//!
//! WHY: the `subtitles` filter handed an embedded track opens the film a second time and streams
//! the whole container before the first frame. Measured cold on a 1.4 GB MKV on a SATA HDD:
//! 14 904 ms and 1 423 MB read with the app's own filter args; 369 ms and 39 MB with no filter;
//! 492 ms and 41 MB from a 30 KB `.ass` extracted once (copy plus the film's header). A sidecar
//! and an MP4+SRT were already fast, and the small test fixtures are warm on an SSD, which is why
//! they never showed the fault.
//!
//! CONTRACT: the hover that starts an extraction draws no subtitles (user choice: "fast, no subs
//! once", no mid-hover upgrade); every later hover reads the copied files.
//! `src/ui/preview_window/video_launch.rs::subtitle_filter` answers `None` while an extraction
//! is pending and after a pass has failed — never the film's own track. The pass runs on its own
//! thread, never waited on by a preview: it starts at the launch (`request_extraction`), and a
//! later launch reads the geometry cache entry `finish` updates when the thread ends.
//!
//! INVARIANT: one film is extracted at a time, and only while its window is showing. Every
//! extraction is a whole read of a film, so two at once read two films for a preview that shows
//! one, and a pass outliving its window is a read nobody waits for. `Slot` (`claim`) holds one
//! slot: a claim for another film drops the running pass, and every way out of a preview — hover
//! ended, pin taken down, pin shown another file — calls `keep_extraction_for` to drop it too. A
//! dropped pass kills its child, discards its half-written folder (`discard`) and is not
//! remembered as a failure, so the next showing starts over; a drop that raced a pass which had
//! already finished keeps what it wrote.
//!
//! CONTRACT: a folder is an answer only when the pass wrote `finished` after its last output
//! AND the `sub<i>.<ext>` files it names hold bytes (`resolve`). A pass cut short with its
//! outputs open, or a folder an older build left after a failure, holds zero-byte or
//! half-written files; naming one to the `subtitles` filter fails filtergraph construction and
//! takes the film down with it on every showing, for good. Anything without the mark is ignored,
//! and the next launch discards the folder and copies again (`discard`).
//!
//! Layout: `<key>/sub<i>.<ext>` per copied track and `<key>/fonts/` for attached fonts, under
//! `general_folder()`; same shape as `src/engines/document_cache.rs` pages and
//! `src/ui/preview_window/image_cache.rs` pictures. `key` is `src/engines/document_cache.rs::key`
//! minus the engine part (one extractor, no second answer to tell apart): a film replaced in
//! place gets a new key instead of the old file's subtitles, and a trim drops a film's whole
//! folder at once.
//!
//! GOTCHA: fonts are dumped in the same single `ffmpeg` pass as the tracks (one read of the
//! film). `-dump_attachment:t ""` (dump every attachment under its own name) is refused by
//! FFmpeg 9.0.2 when an attachment's `filename` tag is absolute: `Filename ... is unsafe`, exit
//! -22, and no subtitle output either because the refusal happens while the input is opened.
//! Fixtures carry absolute tags, so the working spelling is one `-dump_attachment:t:<n>
//! font<n>.ttf` per font (attachment-stream index `n`), relative names made true by running the
//! pass with the fonts folder as cwd: measured to write both subtitle files and both fonts of a
//! two-attachment container in one pass, byte-identical to dumping them separately.
//!
//! GOTCHA: `fontsdir` is measured the same way. FFmpeg 9.0.2 / libass 0.17.5 ("font provider
//! directwrite (with GDI)") with `subtitles='<file>':fontsdir='<dir>'` logs `Loading font file
//! '<dir>\font0.ttf'`; without `fontsdir` it logs nothing and falls back to installed faces.
//! Both values go through `src/ui/preview_window/video_launch.rs::spelled` ->
//! `escape_filter_path` (the escaping the sidecar also gets), which protects the drive colon.
//!
//! Budget: `general_disk_cache_mb` (`limit_bytes`), shared with `src/readers/audio_track/disk.rs`.
//! Trim unit = one film folder (whole; folder dir mtime) or one sound entry (file mtime), oldest
//! first (`trim_folder`). `0` keeps nothing between hovers and skips extraction entirely: it asks
//! for the fast hover without subtitles, the same as a hover before the first extraction has
//! answered.

use super::*;
use std::hash::{Hash, Hasher};

/// Fonts folder under each film's key: `<key>/fonts/`.
/// CONTRACT: `resolve` returns it in `DerivedSubtitles::fonts` only when it holds a file;
/// `video_launch::subtitle_filter` adds it as `fontsdir` only then.
pub(super) const FONTS_FOLDER: &str = "fonts";

/// Prefix of every copied subtitle file under a film's key: `sub<i>.<ext>`.
/// UNIT: `i` is the subtitle-relative stream index (0-based among subtitle streams), the number
/// `-map 0:s:<i>` in `extraction_args` and `SubtitleStreams` both count in.
const SUBTITLE_PREFIX: &str = "sub";

/// Marker file the pass writes after its last output: `<key>/finished`.
/// CONTRACT: the only thing that makes a folder an answer — `resolve` ignores any folder lacking
/// it, and every new pass discards the folder first (`discard`).
const FINISHED_MARKER: &str = "finished";

/// UNIT: seconds; 300. Hard bound on one extraction pass before `copy_out` kills and reaps it.
/// WHY so long: the pass reads the whole film (a 1.4 GB episode measured at 9 659 ms cold), so
/// unlike the probe's `VIDEO_PROBE_TIMEOUT_SECS` it must cover any file size and disk speed; it
/// exists only for an FFmpeg that never returns (gone disk, looping container), guarding against
/// a thread left running for the rest of the session.
pub(super) const SUBTITLE_EXTRACTION_TIMEOUT_SECS: u64 = 300;

/// One extraction pass in the slot: the film it copies and the two switches its thread and its
/// waiters read.
///
/// WHY one slot rather than a list of films: a machine must not read two films at once (each pass
/// is a whole read), and only the film a window is showing is worth reading (see
/// `keep_extraction_for`).
struct Extraction {
    /// Film whose tracks this pass is copying.
    path: PathBuf,
    /// Dropped switch: set (Release) by `Slot::claim`/`Slot::keep` when this pass is no longer
    /// wanted; the owning thread checks it (Acquire), kills the child and gives up.
    dropped: AtomicBool,
    /// Ended switch: set (Release) by `ReleaseOnDrop` when this pass's thread has left — child
    /// reaped, folder settled, trim done. The displacing pass waits on it (Acquire) before
    /// starting its own read.
    ended: AtomicBool,
}

/// Single-slot extraction state machine; the busy rules live here so tests can hold a private
/// `Slot` (`one_extraction_at_a_time_is_the_slot_the_newest_window_takes`) instead of racing the
/// global `RUNNING` that every other test showing or hiding a preview touches.
#[derive(Default)]
struct Slot {
    running: Option<Arc<Extraction>>,
}

impl Slot {
    /// Claim the slot for `path`, answering `(new task, displaced task)` — or `None` when `path`
    /// is already running and has not been dropped.
    ///
    /// INVARIANT: at most one live pass. A still-wanted pass for the same film is reused
    /// (`None`); anything else in the slot — another film, or a dropped pass for this film — is
    /// marked dropped and displaced.
    fn claim(&mut self, path: &Path) -> Option<(Arc<Extraction>, Option<Arc<Extraction>>)> {
        if let Some(current) = self.running.as_ref() {
            if current.path == path && !current.dropped.load(Ordering::Acquire) {
                return None;
            }

            current.dropped.store(true, Ordering::Release);
        }

        let displaced = self.running.take();
        let extraction = Arc::new(Extraction {
            path: path.to_path_buf(),
            dropped: AtomicBool::new(false),
            ended: AtomicBool::new(false),
        });
        self.running = Some(Arc::clone(&extraction));

        Some((extraction, displaced))
    }

    /// Give up the slot only where it still holds `extraction` (`Arc::ptr_eq`).
    ///
    /// WHY the identity check: a displaced task exits after the slot already belongs to the task
    /// that displaced it; without the check it would clear the new owner's claim.
    fn release(&mut self, extraction: &Arc<Extraction>) {
        if self
            .running
            .as_ref()
            .is_some_and(|current| Arc::ptr_eq(current, extraction))
        {
            self.running = None;
        }
    }

    /// Keep only the pass for `keep`; any other pass — or `None`, a preview that has gone (hover
    /// ended, pin taken down) — is marked dropped.
    /// CONTRACT: non-blocking; only the `dropped` switch is set. The owning thread kills its
    /// child on its next look (`EXTRACTION_POLL_MS`), nowhere waited for here.
    fn keep(&mut self, keep: Option<&Path>) {
        let Some(current) = self.running.as_ref() else {
            return;
        };

        if keep != Some(current.path.as_path()) {
            current.dropped.store(true, Ordering::Release);
        }
    }
}

/// The process-global slot: either nothing running or one film's extraction.
static RUNNING: Lazy<Mutex<Slot>> = Lazy::new(|| Mutex::new(Slot::default()));

/// UNIT: milliseconds; 25. Poll interval of a running pass (`copy_out` wait slices,
/// `wait_for_end`).
/// WHY small: it is the only latency a drop has before the child is killed, and the sooner the
/// dropped pass dies the sooner the replacing film gets the disk.
const EXTRACTION_POLL_MS: u64 = 25;

/// UNIT: seconds; 5. Bound `spawn_subtitle_extraction` waits for a displaced pass to set `ended`
/// before starting its own read.
/// WHY: a displaced pass normally notices within one poll (`EXTRACTION_POLL_MS`); this covers
/// only an unkillable child that is never reaped. Past it the new pass starts anyway — a brief
/// overlap beats a wait with no end, and the overlap costs less than the pass being replaced.
const EXTRACTION_HANDOVER_WAIT_SECS: u64 = 5;

/// Root folder of the `general_disk_cache_mb` budget: `<temp>/rust-hover-preview/general`
/// (`src/engines/document_cache.rs::temp_folder`) in production, the same split as the
/// `document`/`image` cache folders.
/// Holds film subtitle folders (`<key>/sub<i>.<ext>`, `<key>/fonts/`) beside audio-track memo
/// entries (`src/readers/audio_track/disk.rs`), both trimmed against this one budget.
/// WHY temp: everything here is derived data — a lost film folder is re-extracted and a lost
/// sound entry re-probed on next use.
pub(crate) fn general_folder() -> PathBuf {
    // Tests get their own root, one folder for the whole test process: an extraction thread
    // writes while the probing test reads. Tests that trim use a per-test folder of their own
    // instead of this root (see `trim_folder`).
    #[cfg(test)]
    let root = std::env::temp_dir().join("rust-hover-preview-subtitle-tests");
    #[cfg(not(test))]
    let root = crate::engines::document_cache::temp_folder().join("general");

    root
}

/// Cache key for one film version: 16 hex chars from `crate::cache::StableHasher` over the
/// lowercased lossy path, `len`, then mtime nanos since `UNIX_EPOCH`.
/// Same ingredients as `src/engines/document_cache.rs::key` minus the engine part (one extractor,
/// no second answer to tell apart). GOTCHA: field order is path, len, mtime — changing ingredients
/// or order invalidates every existing folder (cf. `audio_track/disk.rs::entry_path`, other order).
fn key(source: &Path) -> String {
    let mut hasher = crate::cache::StableHasher::new();
    source.to_string_lossy().to_lowercase().hash(&mut hasher);

    let metadata = std::fs::metadata(source).ok();
    metadata
        .as_ref()
        .map(|metadata| metadata.len())
        .hash(&mut hasher);
    metadata
        .and_then(|metadata| metadata.modified().ok())
        .and_then(|modified| modified.duration_since(SystemTime::UNIX_EPOCH).ok())
        .map(|since| since.as_nanos())
        .hash(&mut hasher);

    format!("{:016x}", hasher.finish())
}

/// Cache folder for one film: `<general_folder>/<key>/`.
pub(super) fn film_folder(path: &Path) -> PathBuf {
    general_folder().join(key(path))
}

/// UNIT: bytes; `general_disk_cache_mb` budget (`sanitize_general_disk_cache_mb`, default
/// `DEFAULT_GENERAL_DISK_CACHE_MB` if the `CONFIG` lock is poisoned) converted MiB -> bytes.
/// Re-read every call rather than cached: the tray can change it at any moment, and the next
/// extraction and trim must see the new value.
fn limit_bytes() -> u64 {
    CONFIG
        .lock()
        .map(|config| sanitize_general_disk_cache_mb(config.general_disk_cache_mb))
        .unwrap_or(DEFAULT_GENERAL_DISK_CACHE_MB) as u64
        * 1024
        * 1024
}

/// Read back what `path`'s cache folder holds: finished, non-empty, drawable `sub<i>.<ext>` files
/// indexed by subtitle-relative slot; `None` when nothing usable exists yet (a hover may spawn
/// an extraction). A folder left by an earlier pass — even one that finished after its hover
/// moved on — is the answer later hovers draw instead of paying the whole-film read.
///
/// `codecs` is the film's subtitle-relative codec names as the probe read them; `tracks.len()` is
/// `codecs.len()`, so a track whose codec has no small form was never written and its slot stays
/// `None` at its own index.
///
/// CONTRACT: a folder answers only with the `finished` marker AND files that hold bytes. Both
/// halves repair a measured fault: a pass killed or failed with outputs open leaves zero-byte
/// files (23 of 30 folders on one machine; one 29-stream film had 29 empty `sub<i>.ass`), and
/// naming one to the `subtitles` filter fails filtergraph construction, taking the player and
/// preview down for good. The marker is written after the pass's last file
/// (`spawn_subtitle_extraction`); anything without it is ignored, and the next launch discards
/// the folder and extracts again.
///
/// Only drawable copies count (`drawable_copy`): a PGS copy an older build left behind is the
/// same failed graph by another road.
pub(super) fn resolve(path: &Path, codecs: &[String]) -> Option<DerivedSubtitles> {
    // Defence in depth: geometry probed while the switch was on, or a pass outliving the switch
    // (`finish` resolves after the switch may have moved). `probe_video_geometry` already zeroes
    // subtitle facts when off; a folder nobody will draw a subtitle from is never an answer.
    if !subtitles_wanted() {
        return None;
    }

    let folder = film_folder(path);

    if !folder.join(FINISHED_MARKER).is_file() {
        return None;
    }

    let mut tracks: Vec<Option<PathBuf>> = vec![None; codecs.len()];
    let mut any = false;

    if let Ok(read) = std::fs::read_dir(&folder) {
        for entry in read.flatten() {
            if !entry.file_type().is_ok_and(|kind| kind.is_file()) {
                continue;
            }

            // Zero bytes is not a copy however it got there: FFmpeg's subtitle demuxers cannot
            // open an empty file, so a filter handed it fails to build and takes the player down
            // with it (see the note above).
            if !entry.metadata().is_ok_and(|metadata| metadata.len() > 0) {
                continue;
            }

            let Some(name) = entry.file_name().to_str().map(str::to_owned) else {
                continue;
            };
            if !drawable_copy(&name) {
                continue;
            }

            let Some(index) = name
                .strip_prefix(SUBTITLE_PREFIX)
                .and_then(|rest| rest.split('.').next())
                .and_then(|index| index.parse::<usize>().ok())
            else {
                continue;
            };

            if let Some(slot) = tracks.get_mut(index) {
                *slot = Some(entry.path());
                any = true;
            }
        }
    }

    if !any {
        return None;
    }

    // Name the fonts folder only when it holds a file: a container with no attached fonts leaves
    // it empty, and a `fontsdir` pointing at an empty folder says nothing.
    let fonts = folder.join(FONTS_FOLDER);
    Some(DerivedSubtitles {
        tracks,
        fonts: holds_files(&fonts).then_some(fonts),
    })
}

/// Whether `folder` exists and holds at least one regular file directly.
fn holds_files(folder: &Path) -> bool {
    std::fs::read_dir(folder).is_ok_and(|read| {
        read.flatten()
            .any(|entry| entry.file_type().is_ok_and(|kind| kind.is_file()))
    })
}

/// Whether `name` has an extension the `subtitles` filter draws: `ass`, `ssa` or `srt` (text
/// subtitles only).
/// CONTRACT: libass refuses every other kind, so no other name in a film folder is an answer
/// whatever wrote it — notably a PGS (`sup`) copy an older build left behind.
fn drawable_copy(name: &str) -> bool {
    matches!(
        Path::new(name)
            .extension()
            .and_then(|extension| extension.to_str()),
        Some("ass" | "ssa" | "srt")
    )
}

/// Whether the extraction pass should start from the probe's facts.
///
/// CONTRACT: true only when all hold — no sidecar beside the film (already a small file to draw),
/// no derived answer yet, `subtitle_streams > 0`, and at least one codec has a small form
/// (`extension`). A film with no copyable track would be a whole read producing nothing.
///
/// Whether a pass is already running is not asked here: `spawn_subtitle_extraction` claims the
/// slot, so two launches of one film race safely.
pub(super) fn extraction_due(
    sidecar: Option<&Path>,
    derived: Option<&DerivedSubtitles>,
    subtitle_streams: usize,
    codecs: &[String],
) -> bool {
    sidecar.is_none()
        && derived.is_none()
        && subtitle_streams > 0
        && codecs.iter().any(|codec| extension(codec).is_some())
}

/// Extension a subtitle track of `codec` is copied out as, or `None` when this app has no small
/// drawable form for it.
///
/// CONTRACT: only the two text muxers FFmpeg's build here has (`ass`, `srt`, measured to exist
/// and accept a copied stream): `ass`/`ssa` -> `ass`; `subrip`/`text`/`mov_text` -> `srt`.
/// Anything else leaves its slot empty — the film draws without that track rather than streaming
/// the film for it.
///
/// GOTCHA: never map a codec the `subtitles` filter cannot draw; PGS is why this is a rule. The
/// filter draws text via libass only (`AV_CODEC_PROP_TEXT_SUB`; logs "Only text based subtitles
/// are currently supported") and a refused file fails filtergraph construction, so the player
/// exits without a window and the preview never appears. A `sup` copy cached under a film's key
/// would be read by every later probe, in memory and on disk (`resolve`).
fn extension(codec: &str) -> Option<&'static str> {
    match codec {
        "ass" | "ssa" => Some("ass"),
        "subrip" | "text" | "mov_text" => Some("srt"),
        _ => None,
    }
}

/// Whether an attachment codec is a font `fontsdir` can use: ffprobe's `ttf` or `otf`.
/// Anything else a container may attach (cover image, chapter file, licence) is never read by
/// `fontsdir`.
fn font_codec(codec: &str) -> bool {
    matches!(codec, "ttf" | "otf")
}

/// argv of the single FFmpeg pass that writes a film's copyable tracks and attached fonts, or
/// `None` when no track has a small form.
///
/// `folder` is the film's cache folder (`film_folder`); tracks are written there as
/// `sub<i>.<ext>` (what `resolve` reads back). Fonts are dumped under relative `font<index>.ttf`
/// names, made true by running the pass with the fonts folder as cwd (`spawn_subtitle_extraction`):
/// names only need to be findable by libass, which reads file content (measured — module doc).
/// GOTCHA: the suffix is always `.ttf`, even for `otf` attachments.
///
/// Pure and kept so: tests assert this argv; running it would need a real film.
pub(super) fn extraction_args(
    folder: &Path,
    path: &Path,
    codecs: &[String],
    attachments: &[String],
) -> Option<Vec<String>> {
    let tracks: Vec<(usize, &'static str)> = codecs
        .iter()
        .enumerate()
        .filter_map(|(index, codec)| extension(codec).map(|extension| (index, extension)))
        .collect();

    if tracks.is_empty() {
        return None;
    }

    let mut args: Vec<String> = ["-y", "-v", "error", "-hide_banner"]
        .iter()
        .map(|argument| argument.to_string())
        .collect();

    // Input options, so they go before `-i` (FFmpeg's own arrangement). `t:<index>` is the
    // attachment-stream index, not a renumbered font slot: a cover image as attachment 0 leaves
    // the fonts at their own numbers.
    for (index, codec) in attachments.iter().enumerate() {
        if font_codec(codec) {
            args.push(format!("-dump_attachment:t:{index}"));
            args.push(format!("font{index}.ttf"));
        }
    }

    args.push("-i".to_string());
    args.push(path.to_string_lossy().into_owned());

    for (index, extension) in tracks {
        args.push("-map".to_string());
        args.push(format!("0:s:{index}"));
        args.push("-c:s".to_string());
        args.push("copy".to_string());
        args.push(
            folder
                .join(format!("sub{index}.{extension}"))
                .to_string_lossy()
                .into_owned(),
        );
    }

    Some(args)
}

/// Copy `path`'s subtitle tracks out on a thread of its own — the one extraction the machine may
/// run (`RUNNING`).
///
/// CONTRACT: returns immediately; nothing waits on it. The window that asked plays without
/// subtitles; every later launch reads what this pass wrote (module doc). Claims the slot for
/// `path` (`claim`): the same film already running is a no-op, another film's pass is dropped.
/// ORDER: the displaced pass sets `ended` (its thread notices within one poll, kills its child)
/// before this pass starts, so two films are never read at once.
///
/// At budget `0` (`limit_bytes`) nothing is extracted: the files would be written and trimmed in
/// the same moment (`sanitize_general_disk_cache_mb`), so a zero budget gets the fast hover
/// without subtitles and never pays the read.
pub(super) fn spawn_subtitle_extraction(path: &Path, codecs: &[String], attachments: &[String]) {
    if limit_bytes() == 0 {
        return;
    }

    let folder = film_folder(path);
    let Some(args) = extraction_args(&folder, path, codecs, attachments) else {
        return;
    };

    let Some((extraction, displaced)) = claim(path) else {
        return;
    };

    let path = path.to_path_buf();
    let codecs = codecs.to_vec();
    let fonts = folder.join(FONTS_FOLDER);
    let marker = folder.join(FINISHED_MARKER);

    std::thread::spawn(move || {
        let _release = ReleaseOnDrop {
            extraction: &extraction,
            slot: &RUNNING,
        };
        // ORDER: wait for the displaced pass to set `ended` (bounded), so the two films are not
        // read at once; `ReleaseOnDrop` sets `ended` after that pass's folder work and trim.
        if let Some(displaced) = displaced {
            wait_for_end(
                &displaced,
                Duration::from_secs(EXTRACTION_HANDOVER_WAIT_SECS),
            );
        }

        // Dropped while waiting: this pass never touched the folder — nothing to kill, remove or
        // record; `ReleaseOnDrop` releases the slot if it still owns it.
        if !extraction.dropped.load(Ordering::Acquire) {
            // INVARIANT: a new pass starts from an empty folder. `discard` removes whatever a
            // previous pass left (zero-byte outputs, stale marker, shapes this build no longer
            // writes); `resolve` would ignore it anyway, but names this pass does not rewrite
            // would otherwise live forever.
            discard(&path);

            // `fonts` must exist as the pass's cwd even when the container attached none; empty
            // is fine — `resolve` names it only when it holds files.
            let ran =
                std::fs::create_dir_all(&fonts).is_ok() && copy_out(&args, &fonts, &extraction);
            let dropped = extraction.dropped.load(Ordering::Acquire);

            // Marker goes down after FFmpeg closed the last file: a folder carrying it holds whole
            // files only. A killed or failed pass leaves files without a marker; both go below.
            let finished = ran && std::fs::write(&marker, b"").is_ok();
            let ok = finished && resolve(&path, &codecs).is_some();

            // Failure or empty result leaves no folder at all, marked or not: a half-written
            // answer must never be read, and the disk is better off without it (`discard`).
            if !ok {
                discard(&path);
            }

            // A drop that produced nothing is not recorded as a failure, so the next showing asks
            // again. A drop that raced a completed pass keeps its answer and reports success
            // (`finish`).
            if !dropped || ok {
                finish(&path, &codecs, ok);
            }

            // Enforce the budget after the outcome is recorded (`trim_folder`).
            trim_now();
        }
    });
}

/// Marks an extraction `ended` and gives its slot back when the thread leaves — normal return,
/// early return or panic — so a panicking pass cannot leave `RUNNING` claimed forever.
/// ORDER: `ended` is set (Release) before the slot lock is taken, after the closure body's
/// folder work and trim; `wait_for_end` relies on that.
struct ReleaseOnDrop<'a> {
    extraction: &'a Arc<Extraction>,
    slot: &'a Mutex<Slot>,
}

impl Drop for ReleaseOnDrop<'_> {
    fn drop(&mut self) {
        self.extraction.ended.store(true, Ordering::Release);
        if let Ok(mut slot) = self.slot.lock() {
            slot.release(self.extraction);
        }
    }
}

/// Ask for `path`'s subtitles to be copied out, when `geometry` says there is something to copy
/// and no copy has answered yet.
///
/// WHY at the launch, not at the probe: a probe runs for files the pointer may only pass over; a
/// launch is a film actually on screen. Every launch road funnels through
/// `src/ui/preview_window/video_playback.rs::start_video_playback_where` (hover install, pin
/// shown another file, seek), so a pass dropped when the user moved on is asked again on the next
/// launch that shows the film.
pub(super) fn request_extraction(path: &Path, geometry: Option<&VideoGeometry>) {
    // Gate on the Subtitles switch (`src/ui/preview_window/video_probe.rs::subtitles_wanted`):
    // this ask spawns a whole-film read, so with the switch off a launch plays without subtitles
    // rather than paying that read on every showing.
    if !subtitles_wanted() {
        return;
    }

    let Some(geometry) = geometry else {
        return;
    };

    // Remembered failure (`finish` set `subtitle_extraction_failed`): not retried until the
    // geometry entry is dropped (`forget_video_geometry`, `clear_video_geometry_cache`, cache
    // eviction); the film plays without subtitles instead of paying a read every launch.
    if geometry.subtitle_extraction_failed {
        return;
    }

    if !extraction_due(
        geometry.sidecar.as_deref(),
        geometry.derived.as_ref(),
        geometry.subtitles.count,
        &geometry.subtitle_codecs,
    ) {
        return;
    }

    spawn_subtitle_extraction(path, &geometry.subtitle_codecs, &geometry.attachment_codecs);
}

/// Keep only the pass for `keep` running; delegates to `Slot::keep` under `RUNNING`.
///
/// Callers: `src/ui/preview_window/requests.rs::{show_preview,show_preview_keyboard,hide_preview}`,
/// `src/ui/preview_window/pin_install.rs`, `src/ui/preview_window/pin_window.rs`. The tray's
/// `Preview Settings → Video → Subtitles` switch drops any running pass via
/// `src/shell/tray/commands/toggles.rs::toggle_video_subtitles` ->
/// `PreviewMessage::KeepExtraction { path: None }` -> `event_loop.rs` (name visible through the
/// `pub(crate) use` re-export in `src/ui/preview_window.rs` and its `use super::*`).
pub(crate) fn keep_extraction_for(keep: Option<&Path>) {
    if let Ok(mut slot) = RUNNING.lock() {
        slot.keep(keep);
    }
}

/// Claim the global slot for `path` (`Slot::claim`); `None` if the `RUNNING` lock is poisoned or
/// the pass is already running.
fn claim(path: &Path) -> Option<(Arc<Extraction>, Option<Arc<Extraction>>)> {
    RUNNING.lock().ok()?.claim(path)
}

/// Sleep-poll (every `EXTRACTION_POLL_MS`) until `extraction.ended` or `timeout`; callers pass
/// `EXTRACTION_HANDOVER_WAIT_SECS`.
fn wait_for_end(extraction: &Arc<Extraction>, timeout: Duration) {
    let deadline = Instant::now() + timeout;

    while !extraction.ended.load(Ordering::Acquire) {
        if Instant::now() >= deadline {
            return;
        }

        std::thread::sleep(Duration::from_millis(EXTRACTION_POLL_MS));
    }
}

/// Run the FFmpeg pass in `workdir` (the fonts folder), answering whether it exited successfully.
///
/// CONTRACT: `false` when FFmpeg is disabled (`crate::formats::codecs::ffmpeg_disabled`), spawn
/// fails, the pass is dropped, or `SUBTITLE_EXTRACTION_TIMEOUT_SECS` elapses; a dropped or timed
/// out child is killed and reaped before returning, and `finish` records the failure. Spawned
/// hidden (`engine_processes::hidden_command`) and adopted into the kill-on-crash job
/// (`engine_processes::adopt`).
/// WHY sliced wait: `WaitForSingleObject` in `EXTRACTION_POLL_MS` slices lets the drop switch
/// and the deadline reach a pass that would otherwise block in `child.wait()`.
fn copy_out(args: &[String], workdir: &Path, extraction: &Extraction) -> bool {
    if crate::formats::codecs::ffmpeg_disabled() {
        return false;
    }

    let child = engine_processes::hidden_command(
        crate::formats::codecs::ffmpeg_program()
            .unwrap_or_else(|| std::path::PathBuf::from("ffmpeg")),
    )
    .args(args)
    .current_dir(workdir)
    .stdin(Stdio::null())
    .stdout(Stdio::null())
    .stderr(Stdio::null())
    .spawn();

    let Ok(mut child) = child else {
        return false;
    };

    engine_processes::adopt(child.id());

    let handle = HANDLE(child.as_raw_handle());
    let deadline = Instant::now() + Duration::from_secs(SUBTITLE_EXTRACTION_TIMEOUT_SECS);
    let poll = Duration::from_millis(EXTRACTION_POLL_MS);

    loop {
        if extraction.dropped.load(Ordering::Acquire) || Instant::now() >= deadline {
            let _ = child.kill();
            let _ = child.wait();
            return false;
        }

        let slice = poll.min(deadline.saturating_duration_since(Instant::now()));
        let waited = unsafe { WaitForSingleObject(handle, slice.as_millis().max(1) as u32) };

        // Anything but WAIT_TIMEOUT: the process ended (WAIT_OBJECT_0), or the wait failed
        // (WAIT_FAILED/WAIT_ABANDONED) — `child.wait()` returns the status or an error; only a
        // successful status is `true`.
        if waited != WAIT_TIMEOUT {
            return child.wait().is_ok_and(|status| status.success());
        }
    }
}

/// Record an extraction outcome in the geometry cache entry for this file version: `derived` on
/// success, `subtitle_extraction_failed` on failure. That entry is how a later launch hears the
/// outcome without waiting on this thread.
///
/// CONTRACT: a missing entry (or an `Unmeasurable` one) is not created — a probe that has not
/// answered yet resolves itself a moment later, and an entry written here alone would race it.
/// Success also tells a pinned window showing this film (`notify_video_subtitles_ready` ->
/// `reload_pinned_subtitles`, which preloads the copy for the pin's next relaunch); hovers are
/// told nothing — the hover was answered without subtitles by design and the next hover reads
/// the copy (`video_launch::subtitle_filter`). Failure tells nobody: the film's own track is
/// never a fallback (`subtitle_filter`).
fn finish(path: &Path, codecs: &[String], ok: bool) {
    // ORDER: read the folder (`resolve`, which takes `CONFIG` inside `subtitles_wanted`) before
    // taking the geometry cache lock; never hold the cache lock across disk reads.
    let derived = ok.then(|| resolve(path, codecs)).flatten();

    let key = VideoGeometryKey {
        path: path.to_path_buf(),
        version: file_version(path),
    };
    let mut cache = video_geometry_cache();
    let Some(ProbedGeometry::Measured(geometry)) = cache.get_mut(&key) else {
        return;
    };

    let ready = match derived {
        Some(derived) => {
            geometry.derived = Some(derived);
            true
        }
        None => {
            geometry.subtitle_extraction_failed = true;
            false
        }
    };
    drop(cache);

    // Pinned window only: a pin already shows this film with a player begun before the copy
    // existed, and the message preloads the copy for its next relaunch
    // (`reload_pinned_subtitles`). Hovers get nothing (see doc above), and a failed pass gets
    // nothing either — `subtitle_filter` never falls back to the film's own track.
    if ready {
        super::requests::notify_video_subtitles_ready(path);
    }
}

/// Remove `path`'s cache folder (`<key>/`): called before every pass and after any pass that
/// failed or was dropped.
///
/// WHY: a half-written folder is worse than none — older builds left folders that poisoned
/// previews, and an unmarked folder still occupies disk. Best-effort: an unremovable folder is
/// left for `trim_folder`; never fails an extraction thread.
fn discard(path: &Path) {
    let _ = std::fs::remove_dir_all(film_folder(path));
}

/// Trim the shared general folder to the current budget now (`trim_folder` + `limit_bytes`).
///
/// Callers: end of every extraction pass; the tray `Performance → Disk Cache → General` setter
/// (`src/shell/tray/commands/setters.rs::set_general_disk_cache_mb`, via the `trim_subtitle_cache`
/// re-export) so a new budget is enforced on the spot; `src/readers/audio_track/disk.rs` write
/// cadence.
pub(crate) fn trim_now() {
    trim_folder(&general_folder(), limit_bytes());
}

/// Trim `folder` to `limit` bytes, oldest unit first.
///
/// UNIT of eviction: a top-level directory (one film folder — one whole answer, all files
/// written by one pass; file-grain trimming would split an answer across states, unlike
/// `src/engines/document_cache.rs` where each file is a whole page) or a top-level file (one
/// sound entry in `src/readers/audio_track/disk.rs` — one file, one answer).
///
/// ORDER: ascending by each unit's own mtime (film folder = dir mtime, last touched when the
/// pass wrote `finished`; sound entry = file mtime), removing until `total <= limit`. One order
/// across both kinds keeps sounds from displacing every film first, or the reverse.
/// CONTRACT: a unit whose removal fails stays counted so the next trim retries it; unreadable
/// folder or `total <= limit` leaves the folder untouched.
pub(super) fn trim_folder(folder: &Path, limit: u64) {
    let Ok(read) = std::fs::read_dir(folder) else {
        return;
    };

    let mut units: Vec<(SystemTime, PathBuf, u64, bool)> = Vec::new();
    let mut total = 0u64;

    for entry in read.flatten() {
        let Ok(kind) = entry.file_type() else {
            continue;
        };

        let bytes = if kind.is_dir() {
            folder_bytes(&entry.path())
        } else if kind.is_file() {
            entry.metadata().map(|metadata| metadata.len()).unwrap_or(0)
        } else {
            continue;
        };
        total += bytes;

        let left = entry
            .metadata()
            .and_then(|metadata| metadata.modified())
            .unwrap_or_else(|_| SystemTime::now());
        units.push((left, entry.path(), bytes, kind.is_dir()));
    }

    if total <= limit {
        return;
    }

    units.sort_by_key(|(left, _, _, _)| *left);

    for (_, path, bytes, whole_folder) in units {
        if total <= limit {
            break;
        }

        let gone = if whole_folder {
            std::fs::remove_dir_all(&path).is_ok()
        } else {
            std::fs::remove_file(&path).is_ok()
        };

        if gone {
            total = total.saturating_sub(bytes);
        }
    }
}

/// Total bytes of every regular file under `folder`, recursively (includes `fonts/`); unreadable
/// entries and folders count 0.
fn folder_bytes(folder: &Path) -> u64 {
    let Ok(read) = std::fs::read_dir(folder) else {
        return 0;
    };

    read.flatten()
        .map(|entry| match entry.file_type() {
            Ok(kind) if kind.is_dir() => folder_bytes(&entry.path()),
            Ok(kind) if kind.is_file() => {
                entry.metadata().map(|metadata| metadata.len()).unwrap_or(0)
            }
            _ => 0,
        })
        .sum()
}

/// Test-only lock serializing every test that moves the process-global `video_subtitles` switch
/// (`VideoSubtitlesSetting`), because tests run in parallel and need the switch at opposite
/// values (extracted-folder tests on, gate tests off).
/// Users: `src/ui/preview_window/subtitle_files/tests.rs`, the `video_launch` sidecar tests
/// (`src/ui/preview_window/video_launch.rs` tests), `src/ui/preview_window/tests/pin_subtitle_reload.rs`.
/// The slot test holds its own `Slot` rather than `RUNNING` for the same isolation reason
/// (`one_extraction_at_a_time_is_the_slot_the_newest_window_takes`).
#[cfg(test)]
pub(super) static SUBTITLE_SWITCH_TESTS: Mutex<()> = Mutex::new(());

/// Test guard that sets `config.video_subtitles` in `stood_at` and restores it on drop, holding
/// `SUBTITLE_SWITCH_TESTS` for its whole lifetime so tests needing opposite answers never overlap.
/// Stand-and-restore follows `src/ui/preview_window/tests/pin_cards.rs::CardFontSettings` (which
/// takes no lock); the lock is added because several test modules touch this switch.
#[cfg(test)]
pub(super) struct VideoSubtitlesSetting {
    was: bool,
    /// Lock held for the test's run; released after `Drop::drop` restores the switch (struct
    /// fields drop after `Drop::drop`).
    _tests: std::sync::MutexGuard<'static, ()>,
}

#[cfg(test)]
impl VideoSubtitlesSetting {
    /// Set `video_subtitles` to `wanted`, holding the prior value to restore on drop; locks
    /// `SUBTITLE_SWITCH_TESTS` first (poison recovered).
    pub(super) fn stood_at(wanted: bool) -> Self {
        let _tests = SUBTITLE_SWITCH_TESTS
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = config.video_subtitles;
        config.video_subtitles = wanted;

        Self { was, _tests }
    }
}

#[cfg(test)]
impl Drop for VideoSubtitlesSetting {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.video_subtitles = self.was;
        }
    }
}

#[cfg(test)]
mod tests;
