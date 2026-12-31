//! ImageMagick engine adapter for engine-only pictures and camera raws.
//!
//! Groups (`src/formats/magick_formats.rs`): `[magick]`-claimed names (`is_the_only_reader`) go
//! straight to ImageMagick; master-list `[image]` names (`is_engine_picture`) are tried by
//! in-app/WIC readers first and fall back to ImageMagick (`src/formats/routing.rs::chain`) when
//! a codec package is missing or a WIC raw frame is only a thumbnail
//! (`codec_frame_is_a_thumbnail`). Without an installed engine `[magick]`-only names show
//! nothing and the fallback group simply has no second reader.
//!
//! CONTRACT: `magick.exe` (ImageMagick 7) or `convert.exe` (ImageMagick 6) converts one file to
//! an 8-bit PNG on stdout; nothing is bundled or linked. The PNG is decoded and scaled like any
//! picture frame, composited over `image_background` (`Backdrop::Image` in
//! `src/formats/routing.rs`), cached as a decoded frame under path + file version + pixel size
//! (`src/ui/preview_window/image_cache.rs`), and persisted as a page in
//! `src/engines/document_cache.rs` (engine name `ENGINE_NAME`) under `image_disk_cache_mb`
//! (`Performance -> Disk Cache -> Image`). The disk page answers hovers whose frame the RAM
//! cache could not hold (evicted, larger than the whole `image_cache_mb` budget, or first hover
//! after a restart); when absent, answering costs one engine launch.
//!
//! ORDER: `request` returns immediately on the preview loop; conversion runs on `WORKER` (one
//! conversion at a time, newest pending request replaces the queued one). Result is reported
//! via `src/ui/preview_window/requests.rs::notify_magick_ready` (`PreviewMessage::MagickReady`),
//! which replays the waiting hover. A conversion outrunning `engine_give_up()`
//! (`engine_give_up_seconds`, clamp `1..=3600`, default `60` s) is killed by `supervisor::wait`
//! (or `supervisor::end_hung` when a new request arrives first), and the file version is put in
//! `REFUSED` so it is not relaunched for this run; like the answer, `REFUSED` is in-memory only
//! and is cleared on sleep resume (`clear_refused`).

use crate::config::config::{decode_budget_bytes, engine_give_up};
use crate::engines::document_cache::{self, PageKind};
use crate::engines::supervisor::{self, Adapter, Worker};
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::process::Stdio;
use std::sync::{mpsc, Mutex};
use std::time::{Duration, SystemTime};

/// Poll interval of `supervisor::wait`'s give-up loop.
const CONVERSION_POLL: Duration = Duration::from_millis(50);
/// Bound on waiting for the stdout reader thread to deliver bytes after the child ended.
///
/// GOTCHA: a descendant that inherits the stdout write end can hold the pipe open past the
/// child's exit; `supervisor::wait` kills the descendant tree, this timeout is the final bound.
const OUTPUT_WAIT: Duration = Duration::from_secs(5);

/// Program names: `magick.exe` (ImageMagick 7) and `convert.exe` (ImageMagick 6).
///
/// GOTCHA: Windows ships its own `convert.exe` (file-system converter) in `System32` on `PATH`;
/// `find_engine` only ever takes `convert.exe` from an ImageMagick/portable folder, never `PATH`.
const ENGINE_IMAGE: &str = "magick.exe";
const LEGACY_ENGINE_IMAGE: &str = "convert.exe";

/// Entry cap of `DEVELOPED_SIZE` and `REFUSED` (`BoundedCache`, LRU eviction on a new key).
/// Bounds a hover sweep over a large folder of raws to one session's working set.
const ANSWERS_MAX_ENTRIES: usize = 512;

/// `document_cache` engine identity hashed into page keys (`src/engines/document_cache.rs::key`);
/// separates this engine's pages from Office/LibreOffice/ebook pages for the same file.
const ENGINE_NAME: &str = "imagemagick";

/// Bits per pixel of a headerless raw sample dump by lowercased extension, or `None` if not a
/// dump. The name defines pixel packing only; dimensions must come from the file length
/// (`raw_geometry`).
///
/// UNIT: 1 = bi-level (`mono`/`group4`); 16 = two 8-bit samples or packed 16-bit pixel
/// (`rgb565`); 24/32/40 = 3/4/5 8-bit samples per pixel.
fn raw_sample_bits(name: &str) -> Option<u64> {
    let bits = match name {
        // 1 bpp: bi-level bitmap, fax bitstream.
        "mono" | "group4" => 1,
        // 8 bpp: grey, colormap index, sensor mosaic.
        "gray" | "map" | "bayer" => 8,
        // 16 bpp: two 8-bit samples/pixel, packed 16-bit pixel, or 4:2:2 chroma with luma.
        "graya" | "bayera" | "rgb565" | "uyvy" | "yuv" | "pal" => 16,
        // 24 bpp: RGB/BGR/YCbCr triple.
        "rgb" | "bgr" | "ycbcr" => 24,
        // 32 bpp: triple + alpha/coverage, CMYK inks, luma + chroma + coverage.
        "rgba" | "bgra" | "rgbo" | "bgro" | "cmyk" | "ycbcra" => 32,
        // 40 bpp: CMYK + coverage.
        "cmyka" => 40,
        _ => return None,
    };

    Some(bits)
}

/// Whether `path` has a raw-sample-dump extension (case-insensitive; see `raw_sample_bits`).
pub fn is_raw_sample(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| extension.to_lowercase())
        .is_some_and(|extension| raw_sample_bits(&extension).is_some())
}

/// Landscape/square shape table tried in order by `raw_geometry`; every entry must divide the
/// pixel count exactly (`width * height == pixels`, exact ratio). Order breaks ties where one
/// pixel count fits several shapes (e.g. 1920x1080 == 1440x1440); transposes are never tried
/// because a dump has no orientation.
const PICTURE_PROPORTIONS: [(u64, u64); 7] =
    [(4, 3), (3, 2), (16, 9), (16, 10), (1, 1), (5, 4), (21, 9)];

/// Shape `(width, height)` of a headerless raw sample dump, derived from file length and pixel
/// bits (`raw_sample_bits`), or `None` if no proportion in `PICTURE_PROPORTIONS` fits exactly.
///
/// CONTRACT: pixel count = `len * 8 / bits` (must divide evenly, non-zero); each axis must be
/// `8..=65535`; the first table entry with an exact integer solution wins (landscape/square
/// only; portrait dumps are read as their landscape transpose). Only file metadata is read; no
/// engine launch. WHY: ImageMagick refuses an un-sized raw (`must specify image size`), and a
/// length fitting no proportion has no correct preview.
pub fn raw_geometry(path: &Path) -> Option<(u32, u32)> {
    let name = path.extension()?.to_str()?.to_lowercase();
    let bits = raw_sample_bits(&name)?;

    let length = std::fs::metadata(path).ok()?.len();
    let total_bits = length.checked_mul(8)?;
    if total_bits % bits != 0 {
        return None;
    }

    let pixels = total_bits / bits;
    if pixels == 0 {
        return None;
    }

    for (across, down) in PICTURE_PROPORTIONS {
        // Exact ratio: `pixels = width * height` and `width * down == height * across`.
        let Some(square) = pixels.checked_mul(down).map(|scaled| scaled / across) else {
            continue;
        };

        let height = integer_sqrt(square);
        if height == 0 || !(8..=65_535).contains(&height) || pixels % height != 0 {
            continue;
        }

        let width = pixels / height;
        if !(8..=65_535).contains(&width) || width * down != height * across {
            continue;
        }

        return Some((width as u32, height as u32));
    }

    None
}

/// Exact floor(sqrt(value)): float estimate corrected by short adjust loops.
fn integer_sqrt(value: u64) -> u64 {
    if value == 0 {
        return 0;
    }

    // Float sqrt is accurate to a few units over u64 file lengths; adjust to exact floor.
    let mut root = (value as f64).sqrt() as u64;

    while root > 0 && root * root > value {
        root -= 1;
    }
    while (root + 1).saturating_mul(root + 1) <= value {
        root += 1;
    }

    root
}

/// Locate ImageMagick: installed `ImageMagick*` folders under `Program Files` and
/// `Program Files (x86)`, then portable `imagemagick/` beside `config.ini` (`config_folder`)
/// and beside the executable, then `magick.exe` on `PATH`.
///
/// ORDER: installed folders, portable config folder, exe-adjacent folder, `PATH`. Installed
/// folders are sorted reverse-lexicographically by folder name (not semantic version order) so
/// the same machine resolves deterministically. First folder holding `magick.exe` or
/// `convert.exe` wins; `convert.exe` is never taken from `PATH` because `System32` has
/// Windows' own `convert.exe` (`ENGINE_IMAGE`).
fn find_engine() -> Option<PathBuf> {
    let mut folders: Vec<PathBuf> = Vec::new();

    for root in [r"C:\Program Files", r"C:\Program Files (x86)"] {
        let Ok(entries) = std::fs::read_dir(root) else {
            continue;
        };

        let mut installed: Vec<PathBuf> = entries
            .flatten()
            .map(|entry| entry.path())
            .filter(|path| {
                path.is_dir()
                    && path
                        .file_name()
                        .and_then(|name| name.to_str())
                        .is_some_and(|name| name.starts_with("ImageMagick"))
            })
            .collect();
        // Reverse name order (not version order): deterministic pick among installed builds.
        installed.sort();
        installed.reverse();

        folders.extend(installed);
    }

    // Portable copies: `imagemagick/` beside `config.ini`, and beside the exe for an unpacked
    // archive.
    if let Some(beside_config) = config_folder() {
        folders.push(beside_config.join("imagemagick"));
    }
    if let Some(own) = std::env::current_exe()
        .ok()
        .and_then(|exe| exe.parent().map(Path::to_path_buf))
        .map(|folder| folder.join("imagemagick"))
    {
        folders.push(own);
    }

    for folder in folders {
        for image in [ENGINE_IMAGE, LEGACY_ENGINE_IMAGE] {
            let program = folder.join(image);
            if program.is_file() {
                return Some(program);
            }
        }
    }

    // PATH last and `magick.exe` only; `convert.exe` there is Windows' own file-system tool.
    std::env::var_os("PATH")
        .map(|path| std::env::split_paths(&path).collect::<Vec<PathBuf>>())
        .unwrap_or_default()
        .into_iter()
        .map(|folder| folder.join(ENGINE_IMAGE))
        .find(|program| program.is_file())
}

/// Folder holding `config.ini` (`src/config/config/settings_io.rs::AppConfig::config_path`).
fn config_folder() -> Option<PathBuf> {
    crate::config::config::AppConfig::config_path()
        .and_then(|path| path.parent().map(Path::to_path_buf))
}

/// Resolved ImageMagick executable (`Lazy`: searched once per process).
static ENGINE: Lazy<Option<PathBuf>> = Lazy::new(find_engine);

/// Whether an ImageMagick installation was found.
pub fn available() -> bool {
    ENGINE.is_some()
}

/// File identity for in-memory answers: path + byte length + mtime; any change makes it a new
/// version to develop again. Missing metadata yields `len = 0`, `modified = None`.
#[derive(Clone, PartialEq, Eq, Hash)]
struct Key {
    path: PathBuf,
    len: u64,
    modified: Option<SystemTime>,
}

fn key_of(path: &Path) -> Key {
    let metadata = std::fs::metadata(path).ok();

    Key {
        path: path.to_path_buf(),
        len: metadata
            .as_ref()
            .map(|metadata| metadata.len())
            .unwrap_or(0),
        modified: metadata.and_then(|metadata| metadata.modified().ok()),
    }
}

/// A developed PNG waiting to be drawn: dimensions from its own PNG header plus the bytes.
///
/// Handed over once via `take_developed`; after drawing only the decoded frame
/// (`image_cache`) and the disk page (`document_cache`) remain.
pub struct Developed {
    /// Dimensions the engine's PNG header reports (fitted into the requested room, not the
    /// requested box itself).
    pub width: u32,
    pub height: u32,
    pub png: Vec<u8>,
}

/// Single in-hand slot: the most recently developed picture (`Held`), taken once by the loader.
/// GOTCHA: not a cache; a newer conversion overwrites an untaken picture.
static LAST: Lazy<Mutex<Option<Held>>> = Lazy::new(|| Mutex::new(None));

/// Developed picture sizes by file + version (`Key`), capped at `ANSWERS_MAX_ENTRIES` (LRU).
///
/// Used by the layout (`dimensions`) and frame-cache keying; in-memory for the run only.
/// Across runs `dimensions` falls back to the persisted page size (`document_cache::size_image`).
static DEVELOPED_SIZE: Lazy<Mutex<crate::cache::BoundedCache<Key, (u32, u32)>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(ANSWERS_MAX_ENTRIES)));

/// Clear `DEVELOPED_SIZE`; called by the away timer
/// (`src/app/away_flush.rs::flush_the_caches`).
///
/// INVARIANT: `REFUSED` is deliberately not cleared here (away flush keeps refusal marks; see
/// `src/app/away_flush.rs` GOTCHA). Clearing a size forces re-measurement from the persisted
/// page (or a fresh conversion if no page exists).
pub(crate) fn clear_developed_sizes() {
    if let Ok(mut sizes) = DEVELOPED_SIZE.lock() {
        sizes.clear();
    }
}

/// Clear `REFUSED`; called on sleep resume (`src/ui/preview_window/event_loop.rs`) because a
/// conversion interrupted by suspend may have failed for suspend reasons rather than the file.
/// The next hover asks the engine again; a genuinely unreadable file/version is refused again.
pub(crate) fn clear_refused() {
    if let Ok(mut refused) = REFUSED.lock() {
        refused.clear();
    }
}

/// File versions (`Key`) the engine failed to develop, in-memory, capped at
/// `ANSWERS_MAX_ENTRIES` (LRU); prevents relaunching on every hover for an unreadable name or a
/// missing delegate. Cleared by `clear_refused`.
static REFUSED: Lazy<Mutex<crate::cache::BoundedCache<Key, ()>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(ANSWERS_MAX_ENTRIES)));

/// Size of the developed picture for `path`, from `DEVELOPED_SIZE` or, if absent, the persisted
/// page header (`document_cache::size_image`); `None` if neither exists.
///
/// CONTRACT: an unmeasurable page (deleted by a temp cleaner, truncated, bad header) is
/// forgotten here (`document_cache::forget_image`) so the next hover develops it instead of
/// waiting on a page nothing can read.
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    let key = key_of(path);

    if let Ok(mut developed) = DEVELOPED_SIZE.lock() {
        if let Some(size) = developed.get(&key) {
            return Some(*size);
        }
    }

    let size = document_cache::size_image(path, ENGINE_NAME);
    let Some(size) = size else {
        document_cache::forget_image(path, ENGINE_NAME);
        return None;
    };

    remember(&key, size);

    Some(size)
}

/// Whether a persisted page for this file version exists (`document_cache::image_page`).
pub fn has_page(path: &Path) -> bool {
    document_cache::image_page(path, ENGINE_NAME).is_some()
}

/// Read the persisted PNG page for this file version, returning its header size and bytes.
///
/// CONTRACT: an unreadable or bad-header page is forgotten (`forget_page`) and returns `None`,
/// so the caller re-develops rather than showing nothing. Decoding happens in
/// `src/ui/preview_window/load.rs::load_magick_picture`.
pub fn read_page(path: &Path) -> Option<Developed> {
    let page = document_cache::image_page(path, ENGINE_NAME)?;

    let Ok(png) = std::fs::read(&page.path) else {
        forget_page(path);
        return None;
    };
    let Some((width, height)) = png_dimensions(&png) else {
        forget_page(path);
        return None;
    };

    Some(Developed { width, height, png })
}

/// Delete the persisted page for this file version (`document_cache::forget_image`). Called by
/// `read_page` on unreadable/bad-header pages and by the loader when page bytes fail to decode
/// (`load_magick_picture`).
pub fn forget_page(path: &Path) {
    document_cache::forget_image(path, ENGINE_NAME);
}

/// Whether this file version is in `REFUSED` (`false` on poisoned lock).
pub fn refused(path: &Path) -> bool {
    let key = key_of(path);

    REFUSED
        .lock()
        .map(|refused| refused.contains_key(&key))
        .unwrap_or(false)
}

/// Whether `LAST` holds the picture for this file version (matches `Key`).
pub fn developed(path: &Path) -> bool {
    let key = key_of(path);

    LAST.lock()
        .map(|last| last.as_ref().is_some_and(|last| last.key == key))
        .unwrap_or(false)
}

/// Take the in-hand picture (`LAST`) if its `Key` matches `path`; leaves another file's picture
/// untouched for its own replayed hover. One-shot: a second call returns `None`.
pub fn take_developed(path: &Path) -> Option<Developed> {
    let key = key_of(path);
    let mut last = LAST.lock().ok()?;

    // Another file's picture is left for its own replayed hover; only the matching key is taken.
    if !last.as_ref().is_some_and(|held| held.key == key) {
        return None;
    }

    last.take().map(|held| Developed {
        width: held.width,
        height: held.height,
        png: held.png,
    })
}

/// In-hand picture plus its `Key` (file + version), so a different file or a re-saved file is
/// never handed another version's picture.
struct Held {
    key: Key,
    width: u32,
    height: u32,
    png: Vec<u8>,
}

/// Queue a conversion of `path` at `room` (display room in pixels,
/// `PendingLoad::room` in `src/ui/preview_window/load_dispatch.rs`), tagged with `generation`;
/// returns immediately.
///
/// `room` is the ceiling the engine writes to (`-resize WxH>`): the hover's own waiting layout
/// is a spinner box at the pointer, not a size to develop for. Output dimensions come from the
/// PNG header (`Developed`), and the layout scales via `scale_dimensions`.
///
/// CONTRACT: no-op unless `magick_formats::is_engine_picture(path) && available() &&
/// !refused(path)`; also no-op if `developed(path)` or `has_page(path)`. A duplicate of the
/// in-flight `path` is dropped (`supervisor::running_source`); a queued request for another file
/// is replaced (newest wins). Completion always notifies via
/// `notify_magick_ready(path, generation, ok)`.
pub fn request(path: &Path, room: (u32, u32), generation: u64) {
    if !crate::formats::magick_formats::is_engine_picture(path) || !available() || refused(path) {
        return;
    }

    // Picture already in hand or persisted on disk for this version: nothing to ask for.
    if developed(path) || has_page(path) {
        return;
    }

    // Kill an in-flight conversion that has outrun the give-up bound before queueing behind it.
    supervisor::end_hung(Adapter::ImageMagick, engine_give_up());

    // Same file already converting: this request is satisfied by that run. Otherwise
    // `WORKER.request` replaces the queued (not yet started) request — newest hover wins.
    if supervisor::running_source(Adapter::ImageMagick).as_deref() == Some(path) {
        return;
    }

    let file = path.to_path_buf();
    WORKER.request(move || {
        // Always notify the waiting hover (ok = true/false). Panic is contained here so
        // `notify_magick_ready` still fires; `Worker::run` contains it too, but would skip the
        // notification and leave the hover waiting.
        let picture =
            std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| develop(&file, room)))
                .unwrap_or(None);

        let ok = picture.is_some();
        if let Some(picture) = picture {
            remember(&picture.key, (picture.width, picture.height));
            // Persist the disk page for later hovers/runs before notifying; store_image writes
            // nothing at image_disk_cache_mb = 0. The current hover draws from `hold` below.
            document_cache::store_image(&file, ENGINE_NAME, PageKind::Png, &picture.png);
            hold(picture);
        } else {
            refuse(&key_of(&file));
        }

        crate::ui::preview_window::notify_magick_ready(&file, generation, ok);
    });
}

/// Conversion thread (no idle hook): one conversion at a time; one pending request slot
/// replaced by the newest request (`src/engines/supervisor.rs::Worker`).
static WORKER: Lazy<Worker> = Lazy::new(|| Worker::new(None));

/// Run the engine on `path` at `room` and return the PNG with its header size; `None` if no
/// engine is resolved, conversion failed/timed out, stdout was empty or over budget, or the PNG
/// header is invalid/zero-sized.
fn develop(path: &Path, room: (u32, u32)) -> Option<Held> {
    let program = ENGINE.as_ref()?;
    let key = key_of(path);

    let png = convert(program, path, room)?;
    let (width, height) = png_dimensions(&png)?;

    Some(Held {
        key,
        width,
        height,
        png,
    })
}

/// How `source` is passed to ImageMagick: direct path normally, stdin when the path contains
/// ImageMagick syntax characters (`[`, `]`, leading `@`) that would be parsed as a subimage
/// list/glob instead of a literal name.
///
/// CONTRACT: `Stdin` argument is `<lowercased-ext>:-` when the extension is non-empty ASCII
/// alphanumeric, else `-`; caller opens `source` as child stdin.
#[derive(Debug, PartialEq, Eq)]
enum MagickInput<'a> {
    Path(&'a Path),
    Stdin(String),
}

fn magick_input_for(source: &Path) -> MagickInput<'_> {
    let text = source.to_string_lossy();
    let needs_stdin = text.contains('[') || text.contains(']') || text.starts_with('@');
    if !needs_stdin {
        return MagickInput::Path(source);
    }

    let arg = source
        .extension()
        .and_then(|ext| ext.to_str())
        .filter(|ext| !ext.is_empty() && ext.bytes().all(|b| b.is_ascii_alphanumeric()))
        .map(|ext| format!("{}:-", ext.to_ascii_lowercase()))
        .unwrap_or_else(|| "-".to_string());
    MagickInput::Stdin(arg)
}

/// Run ImageMagick on `source` at `room` and return raw stdout PNG bytes, or `None`.
///
/// Flags: for a raw-sample dump, `-size WxH -depth 8` precedes the input (`raw_geometry`);
/// input is the path directly, or `<ext>:-` / `-` on stdin for syntax-character names
/// (`magick_input_for`); then `-delete 1--1` (keep frame 0 of multi-frame FITS/DCX/MNG),
/// `-auto-orient` (apply EXIF orientation; required because `-strip` removes EXIF before the
/// loader sees the bytes and `load_magick_picture` does not re-orient), `-resize {w}x{h}>`
/// (display-room ceiling; smaller pictures are not enlarged), `-depth 8` (8-bit channels for
/// 32-bit BGRA frames), `-strip` (drop metadata/ICC/thumbnail), `png:-` (explicit PNG on
/// stdout; the conversion itself writes no temp file).
///
/// GOTCHA: started via `supervisor::hidden_command` -> `CREATE_NO_WINDOW`
/// (`src/app/engine_processes.rs::CREATE_NO_WINDOW`) so no console window appears per launch.
/// GOTCHA: stdout is drained on a separate thread while the child runs (avoids pipe-buffer
/// deadlock) with a strict `decode_budget_bytes()` cap.
fn convert(program: &Path, source: &Path, room: (u32, u32)) -> Option<Vec<u8>> {
    // Raw sample dump: no header, so geometry comes from file length (`raw_geometry`) and is
    // passed as `-size WxH -depth 8` before the input. `-depth 8` stops a Q16 build defaulting
    // raw samples to 16-bit. A dump whose length settles no exact geometry is skipped without
    // launching (the engine would refuse with `must specify image size`).
    let dump = if is_raw_sample(source) {
        match raw_geometry(source) {
            Some((width, height)) => Some(format!("{width}x{height}")),
            None => return None,
        }
    } else {
        None
    };

    let geometry = format!("{}x{}>", room.0.max(1), room.1.max(1));
    let mut child = supervisor::hidden_command(program);

    if let Some(size) = dump.as_deref() {
        child.args(["-size", size, "-depth", "8"]);
    }

    match magick_input_for(source) {
        MagickInput::Path(path) => {
            child.arg(path).stdin(Stdio::null());
        }
        MagickInput::Stdin(arg) => {
            let file = std::fs::File::open(source).ok()?;
            child.arg(arg).stdin(Stdio::from(file));
        }
    }

    let mut child = child
        .arg("-delete")
        .arg("1--1")
        .arg("-auto-orient")
        .arg("-resize")
        .arg(&geometry)
        .arg("-depth")
        .arg("8")
        .arg("-strip")
        .arg("png:-")
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .ok()?;

    // Put the child in the app's kill-on-close job object
    // (`src/app/engine_processes.rs::adopt`) so exiting or crashing the app ends it; not
    // recorded on disk because it is short-lived. A run that outruns the give-up bound is ended
    // by `supervisor::end_hung` via `terminate_verified` with the image + start time
    // `supervisor::begin` captured below (no record exists for `terminate_owned` to verify).
    crate::app::engine_processes::adopt(child.id());

    // Read stdout on its own thread while the child runs: prevents pipe-buffer deadlock.
    // Strict read capped at `decode_budget_bytes()`; overflow or I/O error -> `None`.
    let output = child.stdout.take()?;
    let (written, written_rx) = mpsc::channel();
    std::thread::spawn(move || {
        let png = supervisor::read_stdout_within_budget(output, decode_budget_bytes());
        let _ = written.send(png);
    });

    // Publish the in-flight run so `end_hung` from another `request` can kill it while waiting.
    supervisor::begin(Adapter::ImageMagick, source, child.id());

    let finished = supervisor::wait(&mut child, engine_give_up(), CONVERSION_POLL).is_some();

    supervisor::stop(Adapter::ImageMagick);

    let png = written_rx.recv_timeout(OUTPUT_WAIT).ok().flatten();

    // Killed at the deadline -> `None` even if bytes arrived.
    if !finished {
        return None;
    }

    // Require non-empty stdout; the PNG header is validated by `develop` -> `png_dimensions`.
    png.filter(|png| !png.is_empty())
}

/// Parse PNG dimensions from bytes: checks the 8-byte signature, then reads big-endian width
/// and height at byte offsets 16..20 and 20..24 (IHDR data).
///
/// CONTRACT: `None` if shorter than 24 bytes, bad signature, or width/height is 0. GOTCHA: the
/// IHDR chunk length/type bytes (8..16) are not validated; only signature + fixed offsets.
fn png_dimensions(png: &[u8]) -> Option<(u32, u32)> {
    const SIGNATURE: [u8; 8] = [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
    const IHDR_AT: usize = 16;

    if png.get(..SIGNATURE.len())? != SIGNATURE {
        return None;
    }

    let width = u32::from_be_bytes(png.get(IHDR_AT..IHDR_AT + 4)?.try_into().ok()?);
    let height = u32::from_be_bytes(png.get(IHDR_AT + 4..IHDR_AT + 8)?.try_into().ok()?);

    (width > 0 && height > 0).then_some((width, height))
}

/// Insert `size` into `DEVELOPED_SIZE` (ignores poisoned lock).
fn remember(key: &Key, size: (u32, u32)) {
    let Ok(mut developed) = DEVELOPED_SIZE.lock() else {
        return;
    };

    developed.insert(key.clone(), size);
}

/// Put `picture` in `LAST` (replacing any untaken one) and trim `others_cache`.
fn hold(picture: Held) {
    if let Ok(mut last) = LAST.lock() {
        *last = Some(picture);
    }

    // The held PNG counts against the `Others` memory budget; trim immediately on arrival
    // (`src/others_cache.rs::trim`).
    crate::others_cache::trim();
}

/// Bytes reported for the in-hand picture: `png.capacity()`, or 0 if none/lock poisoned.
pub(crate) fn developed_bytes_held() -> usize {
    LAST.lock()
        .map(|last| last.as_ref().map(|held| held.png.capacity()).unwrap_or(0))
        .unwrap_or(0)
}

/// Drop the in-hand picture and return its freed `png.capacity()`; used by the `others_cache`
/// trim (`src/others_cache.rs::drop_one_from_each`). Safe for drawn frames: `take_developed`
/// already moved the picture out before drawing.
pub(crate) fn drop_the_developed_picture() -> Option<usize> {
    let mut last = LAST.lock().ok()?;
    let held = last.take()?;

    Some(held.png.capacity())
}

/// Empty `LAST`; called by `src/others_cache.rs::flush` (away timer via
/// `src/app/away_flush.rs::flush_the_caches`, and pin detach).
pub(crate) fn clear_developed() {
    if let Ok(mut last) = LAST.lock() {
        *last = None;
    }
}

/// Insert `key` into `REFUSED` (ignores poisoned lock).
fn refuse(key: &Key) {
    let Ok(mut refused) = REFUSED.lock() else {
        return;
    };

    refused.insert(key.clone(), ());
}

#[cfg(test)]
mod tests;
