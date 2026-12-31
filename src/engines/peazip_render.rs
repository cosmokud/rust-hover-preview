//! Archive listings produced by an installed PeaZip; lists archive formats in-app readers lack.
//!
//! XREF: `src/formats/peazip_formats.rs::Backend` (`of` routes by extension; `is_engine_archive`
//! gates on bytes first, name after), `src/readers/archive_listing.rs::{engine_listing,
//! arc_listing, zpaq_listing, zstd_listing, stream_listing, remember_engine_listing, is_listed}`,
//! `src/config/config/defaults.rs::engine_give_up` (`engine_give_up_seconds` in `config.ini`,
//! default `60` s, clamp `1..=3600`).
//!
//! CONTRACT: in-app readers own zip, 7z, rar, tar and `.tar.gz`; `[peazip]` names (`cab`, `iso`,
//! `wim`, `vhd`, `.deb`/`.rpm`, single-stream `.gz`/`.bz2`/`.xz`/`.zst`, ...) are listed by the
//! user's own PeaZip tools; nothing is bundled or linked. `Backend::of(path)` routes: SevenZip
//! `res\bin\7z\7z.exe` (`l -slt --`) for most names; Arc `res\bin\arc\Arc.exe` (`v --`) for
//! `.arc`; Zpaq `res\bin\zpaq\zpaq.exe` (`l`, no `--`) for `.zpaq`; Zstd
//! `res\bin\zstd\zstd.exe` (`-l` frame table) for `zst`/`tzst`/`zstd`. `br`/`bcm`/`lpaq8` have no
//! listing command: `list` returns `stream_listing` (single member name from the file name, size
//! 0, no process); `request` still requires the routed tool (`available_for`) before running.
//!
//! CONTRACT: a tool's printed table of contents is parsed into the same `Listing` shape and
//! in-memory `LISTINGS` cache in `src/readers/archive_listing.rs` under the same path+size+mtime
//! key as in-app readers, and drawn by the same archive page (`src/text/archive_preview.rs`);
//! nothing of the tool itself reaches the screen. A second hover of an unchanged archive is a
//! cache lookup (`is_listed`) and starts nothing.
//!
//! ORDER: `request` returns immediately on the preview loop; one listing runs at a time on
//! `WORKER` (`Worker::new(None)`; a queued request is replaced by a newer one). `contents` spawns
//! the tool, publishes the run via `supervisor::begin(Adapter::PeaZip, source, pid)`, waits with
//! `supervisor::wait(&mut child, engine_give_up(), LISTING_POLL)` and clears it with
//! `supervisor::stop`; `request` calls `supervisor::end_hung` first. A missing tool, failed
//! spawn, timeout/give-up, `decode_budget()` overflow, empty/unparseable report or panic leaves no
//! listing (a non-zero exit after a parsed report yields a listing marked `read_truncated`);
//! `request` then stores the file version in `REFUSED` (in-memory `BoundedCache`, cap
//! `ANSWERS_MAX_ENTRIES`, `Key` = path+len+mtime) and still sends
//! `src/ui/preview_window/requests.rs::notify_peazip_ready(path, generation, ok)` so the waiting
//! hover is answered. `REFUSED` is cleared on sleep resume by `clear_refused`
//! (`src/ui/preview_window/event_loop.rs`, `RESUME_FROM_SLEEP` branch) and lost on restart; a
//! rewritten file (new size/mtime) is asked again.
//!
//! GOTCHA: zpaqfranz shipped in PeaZip 10.9.0 never returns on a non-zpaq file; the give-up bound
//! ends it and refuses that file version. `peazip.exe` is a windowed frontend whose `-ext2list`
//! switch shows a window; it is never launched, only the bundled archivers are.
//!
//! WHY no TTL: this is a converter (given an archive, prints, exits), shaped like
//! `src/engines/imagemagick_render.rs`, not a kept engine like
//! `src/engines/libreoffice_render.rs`; nothing is held open between files. The `Engine` submenu
//! (`src/shell/tray/menus.rs`) has `… TTL` rows for Office/WebView/MPV/f3d and none for PeaZip;
//! faster repeat hovers come from the listing cache (see `docs/tray.md`).

use crate::config::config::engine_give_up;
use crate::engines::supervisor::{self, Adapter, Worker};
use crate::formats::peazip_formats::Backend;
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::process::{ExitStatus, Stdio};
use std::sync::{mpsc, Mutex};
use std::time::{Duration, SystemTime};

/// Poll interval passed to `supervisor::wait` while a listing runs.
/// UNIT: milliseconds (50).
const LISTING_POLL: Duration = Duration::from_millis(50);

/// Bound on waiting for the stdout reader thread after the child has ended.
/// UNIT: seconds (5).
/// WHY: report bytes are drained on a separate thread so a 20k-entry listing cannot deadlock on the
/// pipe; a normal exit closes the pipe so this is a formality, except for a tool that leaves
/// another process holding the write end.
const OUTPUT_WAIT: Duration = Duration::from_secs(5);

/// Capacity (`BoundedCache` LRU entries) of `REFUSED` only; caps refused file versions for the run.
/// (Listed archives are held separately by `src/readers/archive_listing.rs::LISTINGS`.)
const ANSWERS_MAX_ENTRIES: usize = 512;

/// PeaZip installation folder name under the two Program Files roots (portable roots use lowercase
/// `peazip` beside `config.ini` / the executable).
const ENGINE_FOLDER: &str = "PeaZip";

/// Installed PeaZip tools located once at startup; `None` for any tool this installation lacks.
///
/// GOTCHA: never launches `peazip.exe` itself: it is a windowed frontend whose `-ext2list` switch
/// shows a listing window rather than printing to stdout; only the bundled archivers
/// (`Backend::program`) are run. Each tool is probed separately, so a portable copy carrying a few
/// still answers for the names those few read and shows nothing for the rest.
struct Backends {
    seven_zip: Option<PathBuf>,
    arc: Option<PathBuf>,
    zpaq: Option<PathBuf>,
    zstd: Option<PathBuf>,
    brotli: Option<PathBuf>,
    bcm: Option<PathBuf>,
    lpaq: Option<PathBuf>,
}

impl Backends {
    /// Tool path for `backend`, or `None` when this installation does not carry it.
    fn program(&self, backend: Backend) -> Option<&Path> {
        match backend {
            Backend::SevenZip => self.seven_zip.as_deref(),
            Backend::Arc => self.arc.as_deref(),
            Backend::Zpaq => self.zpaq.as_deref(),
            Backend::Zstd => self.zstd.as_deref(),
            Backend::Brotli => self.brotli.as_deref(),
            Backend::Bcm => self.bcm.as_deref(),
            Backend::Lpaq => self.lpaq.as_deref(),
        }
    }
}

/// Roots searched for a PeaZip installation, in order.
/// ORDER: 64-bit Program Files `PeaZip`, 32-bit Program Files `PeaZip`, `<config.ini dir>\peazip`,
/// `<exe dir>\peazip` (the last two are portable copies beside `config.ini` and the app).
/// GOTCHA: `PATH` is never searched: a `7z.exe` from another product has no PeaZip codecs beside it
/// and is not the user's PeaZip installation.
fn installation_folders() -> Vec<PathBuf> {
    let mut roots: Vec<PathBuf> = vec![
        Path::new(r"C:\Program Files").join(ENGINE_FOLDER),
        Path::new(r"C:\Program Files (x86)").join(ENGINE_FOLDER),
    ];

    if let Some(beside_config) = config_folder() {
        roots.push(beside_config.join("peazip"));
    }
    if let Some(beside_app) = std::env::current_exe()
        .ok()
        .and_then(|exe| exe.parent().map(Path::to_path_buf))
    {
        roots.push(beside_app.join("peazip"));
    }

    roots
}

/// Locate `backend.program()` under `installation_folders()` in order; first `is_file()` wins,
/// `None` if absent everywhere.
fn find_program(backend: Backend) -> Option<PathBuf> {
    installation_folders()
        .into_iter()
        .map(|folder| folder.join(backend.program()))
        .find(|program| program.is_file())
}

/// Directory containing `config.ini` (`AppConfig::config_path().parent()`); `installation_folders`
/// probes `<dir>\peazip` under it. `None` if no config path.
fn config_folder() -> Option<PathBuf> {
    crate::config::config::AppConfig::config_path()
        .and_then(|path| path.parent().map(Path::to_path_buf))
}

/// Installed tools probed once per process (`Lazy`); `src/formats/codecs.rs::engines` ORs in
/// winget-installed PeaZip for the Install row, but this Lazy does not re-probe after a mid-run
/// install.
static BACKENDS: Lazy<Backends> = Lazy::new(|| Backends {
    seven_zip: find_program(Backend::SevenZip),
    arc: find_program(Backend::Arc),
    zpaq: find_program(Backend::Zpaq),
    zstd: find_program(Backend::Zstd),
    brotli: find_program(Backend::Brotli),
    bcm: find_program(Backend::Bcm),
    lpaq: find_program(Backend::Lpaq),
});

/// Whether the console archiver (`SevenZip`) is installed: the tool most `[peazip]` names route
/// to, and the engine's `available` for the Install row (`src/formats/codecs.rs::engines`).
/// Per-name availability is `available_for(path)`, not this.
pub fn available() -> bool {
    BACKENDS.seven_zip.is_some()
}

/// Whether the tool routed to `path` by `Backend::of(path)` is installed; gates hovers on this
/// name. A machine without PeaZip has none; a portable copy carrying a few answers only for the
/// names those few read.
pub fn available_for(path: &Path) -> bool {
    BACKENDS.program(Backend::of(path)).is_some()
}

/// Refusal key: file path + size (`len`) + `modified` time; a rewritten file gets a new key.
#[derive(Clone, PartialEq, Eq, Hash)]
struct Key {
    path: PathBuf,
    len: u64,
    modified: Option<SystemTime>,
}

impl Key {
    /// Build the key from `path`'s metadata; missing/unreadable metadata yields `len = 0`,
    /// `modified = None`.
    fn of(path: &Path) -> Self {
        let metadata = std::fs::metadata(path).ok();

        Self {
            path: path.to_path_buf(),
            len: metadata
                .as_ref()
                .map(|metadata| metadata.len())
                .unwrap_or(0),
            modified: metadata.and_then(|metadata| metadata.modified().ok()),
        }
    }
}

/// File versions the engine will not list again this run (`BoundedCache` LRU, cap
/// `ANSWERS_MAX_ENTRIES`), keyed by `Key`.
///
/// WHY: formats needing a missing delegate, encrypted tables of contents, non-archives and panics
/// yield no listing; without the mark every hover would launch the engine again for the same
/// answer. INVARIANT: in-memory only (not disk); cleared by `clear_refused` on resume, lost on
/// restart; `Key` includes size+mtime so a rewritten file is asked again.
static REFUSED: Lazy<Mutex<crate::cache::BoundedCache<Key, ()>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(ANSWERS_MAX_ENTRIES)));

/// Whether `REFUSED` holds this file version; poisoned lock -> `false` (ask again).
pub fn refused(path: &Path) -> bool {
    let key = Key::of(path);

    REFUSED
        .lock()
        .map(|refused| refused.contains_key(&key))
        .unwrap_or(false)
}

/// Clear all refusal marks (`REFUSED`); called on sleep resume from
/// `src/ui/preview_window/event_loop.rs` (`RESUME_FROM_SLEEP` branch).
/// WHY: a listing in flight across suspend can fail because of the suspend rather than the
/// archive; without clearing, that file version would be denied for the rest of the run. A file
/// that genuinely cannot be listed is refused again on its next hover.
pub(crate) fn clear_refused() {
    if let Ok(mut refused) = REFUSED.lock() {
        refused.clear();
    }
}

/// Whether `src/readers/archive_listing.rs::LISTINGS` already holds a listing for `path` (cache
/// probe only, no archive read); forwards to `is_listed`. Covers both in-app and engine listings.
/// XREF: checked by `request` and `src/ui/preview_window/engine_render.rs::peazip_render_is_due`.
pub fn listed(path: &Path) -> bool {
    crate::readers::archive_listing::is_listed(path)
}

/// Ask the engine for a listing of `path`; returns immediately, answer arrives later via
/// `remember_engine_listing` (success) or `refuse` (failure) plus `notify_peazip_ready` replay.
/// CONTRACT: no-op unless `is_engine_archive(path)`, `available_for(path)`, not `refused`, and not
/// `listed`. A request for the file already in flight (`supervisor::running_source`) is a no-op.
pub fn request(path: &Path, generation: u64) {
    if !crate::formats::peazip_formats::is_engine_archive(path)
        || !available_for(path)
        || refused(path)
        || listed(path)
    {
        return;
    }

    // ORDER: end a run that has outrun the give-up bound before queueing; killing it frees the
    // worker thread and the slot for the file now waiting.
    supervisor::end_hung(Adapter::PeaZip, engine_give_up());

    // CONTRACT: a request for the file already being listed is a duplicate no-op; a request queued
    // while another runs sits in `WORKER`'s one slot and is replaced by a newer request (newest
    // hover wins).
    if supervisor::running_source(Adapter::PeaZip).as_deref() == Some(path) {
        return;
    }

    let file = path.to_path_buf();
    WORKER.request(move || {
        // INVARIANT: the hover waiting on this file is answered on every path.
        // `src/engines/supervisor.rs::Worker::run` already catches panics to keep the thread alive;
        // this inner catch is what still records the refusal and sends
        // `notify_peazip_ready(..., false)` when `list` panics, so the spinner is released.
        let listing =
            std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| list(&file))).unwrap_or(None);

        let ok = listing.is_some();
        if let Some(listing) = listing {
            crate::readers::archive_listing::remember_engine_listing(&file, listing);
        } else {
            refuse(&Key::of(&file));
        }

        crate::ui::preview_window::notify_peazip_ready(&file, generation, ok);
    });
}

/// Single listing thread (`on_idle = None`): waits on its slot between runs; queued work is replaced
/// by newer requests (`src/engines/supervisor.rs::Worker::request`).
static WORKER: Lazy<Worker> = Lazy::new(|| Worker::new(None));

/// List `path` with the backend routed by `Backend::of(path)`.
/// CONTRACT: `None` on missing metadata, missing routed tool (for a listing backend), failed
/// spawn, give-up/timeout, `decode_budget()` overflow, or an empty/unparseable report (archives the
/// tool cannot open, encrypted tables of contents). Single-stream `br`/`bcm`/`lpaq8`
/// (`!has_a_listing`) return `stream_listing(path, file_size)` without starting a process.
/// CONTRACT: a parsed listing gets `read_truncated = true` when the tool exit status is non-zero or
/// the parser already flagged truncation.
fn list(path: &Path) -> Option<crate::readers::archive_listing::Listing> {
    let backend = Backend::of(path);
    let file_size = std::fs::metadata(path).ok()?.len();

    if !backend.has_a_listing() {
        return crate::readers::archive_listing::stream_listing(path, file_size);
    }

    let program = BACKENDS.program(backend)?;
    let (report, status) = contents(backend, program, path)?;

    let mut listing = match backend {
        Backend::SevenZip => {
            crate::readers::archive_listing::engine_listing(&report, path, file_size)
        }
        Backend::Arc => crate::readers::archive_listing::arc_listing(&report, file_size),
        Backend::Zpaq => crate::readers::archive_listing::zpaq_listing(&report, file_size),
        Backend::Zstd => crate::readers::archive_listing::zstd_listing(&report, path, file_size),
        // GOTCHA: unreachable while `has_a_listing()` returned early above; arm kept for exhaustive
        // routing.
        Backend::Brotli | Backend::Bcm | Backend::Lpaq => None,
    }?;

    // CONTRACT: a non-zero exit after a parsed report marks the listing truncated (the page states
    // the caveat); a failed or given-up run already returned `None` from `contents`.
    listing.read_truncated = !status.success() || listing.read_truncated;

    Some(listing)
}

/// Run the backend's listing command on `source` and return `(report_text, exit_status)`.
///
/// CONTRACT: args per backend (measured against PeaZip 10.9.0): SevenZip `l -slt --`; Arc `v --`;
/// Zpaq `l` (no `--`: zpaq prints usage on `--`, parsed as no report); Zstd `-l` (frame table, which
/// reports uncompressed size SevenZip leaves blank). `--` keeps a dash-leading file name an
/// argument. Brotli/Bcm/Lpaq return `None` without spawning.
/// CONTRACT: stdin and stderr are `Stdio::null()`: an encrypted archive prompts for a password on
/// stdin, and null stdin ends input so the tool gives up instead of hanging the preview.
/// GOTCHA: spawned through `supervisor::hidden_command` (`CREATE_NO_WINDOW`, see
/// `src/app/engine_processes.rs::CREATE_NO_WINDOW`), so console archivers show no console window
/// over the pointer; `adopt(child.id())` puts the child in the job object
/// (`src/app/engine_processes.rs::adopt`) without a disk record (short-lived listing). A listing
/// that outruns the give-up bound is ended by `supervisor::end_hung` via `terminate_verified`
/// with the image + start time `supervisor::begin` captured (no record exists for
/// `terminate_owned` to verify).
/// ORDER: spawn -> adopt -> stdout reader thread (`supervisor::read_stdout_within_budget` with
/// `decode_budget()`) -> `supervisor::begin(Adapter::PeaZip, source, pid)` -> `supervisor::wait`
/// with `engine_give_up()`/`LISTING_POLL` -> `supervisor::stop` -> `recv_timeout(OUTPUT_WAIT)`.
/// CONTRACT: `None` if stdout cannot be taken, reader sent `None` (I/O error or bytes over
/// `decode_budget()`), `supervisor::wait` returned `None` (outran give-up or wait error), or the
/// reader thread did not send within `OUTPUT_WAIT`.
fn contents(backend: Backend, program: &Path, source: &Path) -> Option<(String, ExitStatus)> {
    let mut command = supervisor::hidden_command(program);

    match backend {
        Backend::SevenZip => {
            command.args(["l", "-slt", "--"]);
        }
        Backend::Arc => {
            command.args(["v", "--"]);
        }
        Backend::Zpaq => {
            command.arg("l");
        }
        Backend::Zstd => {
            command.arg("-l");
        }
        Backend::Brotli | Backend::Bcm | Backend::Lpaq => return None,
    }

    let mut child = command
        .arg(source)
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .ok()?;

    // GOTCHA: adopted into the job object without a disk record: a listing lives a fraction of a
    // second, so recording it would write and strike a record inside the hover, while the job still
    // answers for a process left behind (`src/app/engine_processes.rs::adopt`). `begin` below
    // captures the child's image + start time so `supervisor::end_hung` can verify and end a listing
    // that outruns the give-up bound without a record.
    crate::app::engine_processes::adopt(child.id());

    let output = child.stdout.take()?;
    let (written, written_rx) = mpsc::channel();
    std::thread::spawn(move || {
        let report = supervisor::read_stdout_within_budget(output, decode_budget());
        let _ = written.send(report);
    });

    // ORDER: publish the run (`supervisor::begin`) before waiting so another thread's
    // `supervisor::end_hung` can verify and end this pid while this thread blocks in `wait`.
    supervisor::begin(Adapter::PeaZip, source, child.id());

    let status = supervisor::wait(&mut child, engine_give_up(), LISTING_POLL);

    supervisor::stop(Adapter::PeaZip);

    let report = written_rx.recv_timeout(OUTPUT_WAIT).ok().flatten();

    let (report, status) = (report?, status?);

    // CONTRACT: report bytes are decoded lossily (`from_utf8_lossy`, invalid bytes -> U+FFFD); the
    // parser (`engine_listing` etc.) decides whether the text yields a listing.
    Some((String::from_utf8_lossy(&report).into_owned(), status))
}

/// Current `decode_budget_bytes()` (bytes one hover may read), read from `CONFIG` on every listing
/// so an edited `decode_budget_gb` applies without restart.
fn decode_budget() -> u64 {
    crate::config::config::decode_budget_bytes()
}

/// Insert `key` into `REFUSED`; no-op if the mutex is poisoned. `BoundedCache::insert` evicts the
/// least-recently-used key at `ANSWERS_MAX_ENTRIES`.
fn refuse(key: &Key) {
    let Ok(mut refused) = REFUSED.lock() else {
        return;
    };

    refused.insert(key.clone(), ());
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::time::Instant;

    /// `is_engine_archive` rejects formats in-app readers and other preview kinds own (zip/7z/rar/
    /// tar.gz, png, mp4, svg, pdf, txt, ttf, pmd, swf) and accepts `[peazip]` names (cab, iso, msi,
    /// bz2, zst).
    #[test]
    fn asks_the_engine_only_about_the_names_it_reads() {
        for name in [
            "archive.zip",
            "archive.7z",
            "archive.rar",
            "sources.tar.gz",
            "photo.png",
            "clip.mp4",
            "drawing.svg",
            "report.pdf",
            "notes.txt",
            "font.ttf",
            "document.pmd",
            "animation.swf",
        ] {
            assert!(
                !crate::formats::peazip_formats::is_engine_archive(Path::new(name)),
                "`{name}` is not one of its formats"
            );
        }

        for name in [
            "backup.cab",
            "image.iso",
            "package.msi",
            "readme.bz2",
            "readme.zst",
        ] {
            assert!(
                crate::formats::peazip_formats::is_engine_archive(Path::new(name)),
                "`{name}` is one of its formats"
            );
        }
    }

    /// A name `is_engine_archive` rejects puts nothing in `WORKER`'s queue (`photo.png`).
    #[test]
    fn queues_nothing_for_a_name_it_does_not_read() {
        assert!(
            !WORKER.take_queued(),
            "the slot is empty before anything is asked of the engine"
        );

        request(Path::new("photo.png"), 7);

        assert!(
            !WORKER.take_queued(),
            "the engine is not asked about a name no list of its own holds"
        );
    }

    /// `REFUSED` keyed by path+size+mtime: other paths miss; `clear_refused` clears the mark; a
    /// rewritten file (new version) is not refused.
    #[test]
    fn remembers_a_refusal_for_the_version_of_the_file_it_was_read_from() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-peazip-tests")
            .join("remembering");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let archive = folder.join("backup.cab");
        std::fs::write(&archive, b"a cabinet, of a sort").expect("a written file");

        refuse(&Key::of(&archive));
        assert!(refused(&archive));
        assert!(!refused(&folder.join("other.cab")));

        // CONTRACT: clear_refused (sleep resume) clears the mark so the file is asked again.
        clear_refused();
        assert!(!refused(&archive));
        refuse(&Key::of(&archive));
        assert!(refused(&archive));

        // CONTRACT: rewriting the file changes size/mtime -> new Key -> not refused.
        std::fs::write(&archive, b"a cabinet, edited and then some").expect("a written file");
        assert!(!refused(&archive));

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// `supervisor::end_hung(Adapter::PeaZip, ..)` reaches only a process this app started and only
    /// after it outruns the bound: a `ping -n 30` stand-in recorded as `ping.exe` (verified image
    /// name) is left alone while fresh and terminated once `end_hung` is called with
    /// `Duration::ZERO`; `supervisor::stop` clears the in-flight table.
    /// Locks `src/app/engine_processes.rs::STAND_IN` and `src/engines/supervisor.rs::IN_FLIGHT_TAKEN`
    /// to avoid cross-test races.
    #[test]
    fn ends_a_listing_only_once_it_has_outrun_the_give_up() {
        let _stand_in = crate::app::engine_processes::STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let _in_flight = crate::engines::supervisor::IN_FLIGHT_TAKEN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let mut engine = crate::app::engine_processes::hidden_command("ping")
            .args(["-n", "30", "127.0.0.1"])
            .stdout(std::process::Stdio::null())
            .spawn()
            .expect("a process to stand in for the engine");
        let pid = engine.id();

        assert!(
            crate::app::engine_processes::processes_named("ping.exe").contains(&pid),
            "the stand-in runs the image the record below names it by"
        );
        crate::app::engine_processes::record("ping.exe", pid);

        // Fresh run (bound = engine_give_up()): not outrun, so left running.
        supervisor::begin(Adapter::PeaZip, Path::new("backup.cab"), pid);
        supervisor::end_hung(Adapter::PeaZip, crate::config::config::engine_give_up());
        assert!(
            crate::app::engine_processes::is_running(pid),
            "a listing that has just started is not an engine to end"
        );

        // CONTRACT: `Duration::ZERO` makes the run outrun immediately; `end_hung` terminates it.
        supervisor::end_hung(Adapter::PeaZip, Duration::ZERO);
        assert!(
            !crate::app::engine_processes::is_running(pid),
            "the engine a listing has outrun is ended"
        );

        supervisor::stop(Adapter::PeaZip);
        let _ = engine.wait();
    }

    /// Every tool found lives inside a `PeaZip` folder and is the file name `Backend::program`
    /// names (the installation's own archivers, never a same-named binary from elsewhere);
    /// `available()` tracks `BACKENDS.seven_zip`, and `available_for` routes by extension
    /// (`zpaq` -> zpaq, `cab` -> seven_zip). Expectations adapt to whichever tools this machine has.
    #[test]
    fn finds_the_tools_inside_an_installation_and_never_one_of_its_own() {
        for backend in [
            Backend::SevenZip,
            Backend::Arc,
            Backend::Zpaq,
            Backend::Zstd,
            Backend::Brotli,
            Backend::Bcm,
            Backend::Lpaq,
        ] {
            let program = match backend {
                Backend::SevenZip => &BACKENDS.seven_zip,
                Backend::Arc => &BACKENDS.arc,
                Backend::Zpaq => &BACKENDS.zpaq,
                Backend::Zstd => &BACKENDS.zstd,
                Backend::Brotli => &BACKENDS.brotli,
                Backend::Bcm => &BACKENDS.bcm,
                Backend::Lpaq => &BACKENDS.lpaq,
            };

            // Tool not carried: skip; routing is asserted by
            // `src/formats/peazip_formats.rs::tests::routes_a_name_to_the_tool_that_reads_it` and
            // `available_for` below.
            let Some(program) = program else {
                continue;
            };

            assert!(
                program.is_file(),
                "a tool that was found is a program that is there"
            );
            assert_eq!(
                program.file_name().and_then(|name| name.to_str()),
                backend
                    .program()
                    .rsplit('\\')
                    .next()
                    .map(str::to_string)
                    .as_deref(),
                "{backend:?} runs under the name its own path inside the installation ends with"
            );

            // Path must contain a `\PeaZip\` segment (case-insensitive), which a PATH copy would not.
            let inside = program.to_string_lossy().replace('/', "\\");
            assert!(
                inside
                    .to_lowercase()
                    .contains(&format!("\\{}\\", ENGINE_FOLDER.to_lowercase())),
                "{backend:?} is inside a PeaZip folder: {inside}"
            );
        }

        assert_eq!(
            available(),
            BACKENDS.seven_zip.is_some(),
            "and whether an engine is installed is the answer the tray's own row goes by"
        );

        // CONTRACT: `available_for` checks the routed tool per name: a machine with only SevenZip
        // answers for `.cab` and not `.zpaq`.
        assert_eq!(
            available_for(Path::new("backup.zpaq")),
            BACKENDS.zpaq.is_some(),
            "a `.zpaq` is answered where zpaq is installed"
        );
        assert_eq!(
            available_for(Path::new("backup.cab")),
            BACKENDS.seven_zip.is_some(),
            "and a `.cab` where the console archiver is"
        );
    }

    /// Probe of `list` against the installed SevenZip: a generated `.xz` is expected to yield a
    /// table of contents, a text `.cab` to yield `None`; neither writes a cache/refusal mark, and
    /// the probe folder is removed at the end. Ignored (`starts the installed PeaZip`); run manually
    /// with `cargo test -- --ignored --nocapture engine_listing_probe`.
    #[test]
    #[ignore = "starts the installed PeaZip"]
    fn engine_listing_probe() {
        let Some(program) = BACKENDS.program(Backend::SevenZip) else {
            println!("no PeaZip installed: nothing to measure");
            return;
        };
        println!("engine: {}", program.display());

        let folder = std::env::temp_dir().join("rust-hover-preview-peazip-probe");
        std::fs::create_dir_all(&folder).expect("a probe folder");

        // Create `probe-source.txt.xz` with the same SevenZip (`a -txz -y`): `.xz` has no in-app
        // reader and is single-stream (no member name inside; `stream_member_name` derives it from
        // the archive name, `src/readers/archive_listing/engine_reports.rs::stream_member_name`).
        let source = folder.join("probe-source.txt");
        std::fs::write(&source, b"a text file, to be compressed\n").expect("a written file");

        let sample = folder.join("probe-source.txt.xz");
        let made = crate::app::engine_processes::hidden_command(program)
            .args(["a", "-txz", "-y"])
            .arg(&sample)
            .arg(&source)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .status();
        println!("an archive to list: {made:?}");

        let started = Instant::now();
        let listed = list(&sample);
        println!(
            "listing it: {:?} entries in {:?}",
            listed
                .as_ref()
                .map(|listing| listing.entries.len())
                .unwrap_or(0),
            started.elapsed()
        );
        if let Some(listing) = &listed {
            for entry in listing.entries.iter().take(5) {
                println!(
                    "  {} ({} bytes, packed {:?}, dir {})",
                    entry.name, entry.size, entry.packed, entry.is_dir
                );
            }
        }

        // Non-archive `.cab`: `list` returns `None` and writes no cache or refusal mark (that is
        // `request`'s worker, not `list`).
        let broken = folder.join("probe.cab");
        std::fs::write(&broken, b"not an archive at all").expect("a written file");
        println!("a file it cannot read: {:?}", list(&broken));

        let _ = std::fs::remove_dir_all(&folder);
    }
}
