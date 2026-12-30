//! Design documents, and LibreOffice-drawn fallback pages for Office documents, rendered by an
//! installed LibreOffice.
//!
//! WHY: CorelDRAW (`.cdr`) has no in-app reader (proprietary vector format); LibreOffice's
//! Document Liberation Project filters (`libcdr` and the rest) parse the drawing and write a
//! PDF page, which `src/readers/pdf_preview.rs` draws at any preview size. `cdr` is in
//! `[libre]` only (`src/formats/lists/built_ins.rs::DEFAULT_LIBRE_EXTENSIONS`); the
//! `PreviewType::Libre` reader chain is `[Reader::LibreOffice]` alone
//! (`src/formats/routing.rs::chain`), so without an installed engine those files preview
//! nothing — there is no in-file-picture fallback for `[libre]` (only `PreviewType::Design`
//! keeps `[Reader::LibreOffice, Reader::Native]`, and `cdr` is not in `[design]`).
//!
//! CONTRACT: nothing bundled or linked — the user's own installation is detected in the two
//! standard Program Files locations or beside `config.ini` (`libreoffice/program`) and run as
//! the user; an explicit `AppConfig::libreoffice_path` overrides while it is still a file (see
//! `soffice`, `program_in`).
//! CONTRACT: a conversion result is kept as a PDF page keyed by document path, version (size
//! and mtime) and engine name (`src/engines/document_cache.rs::key`); later hovers read it.
//! Only one conversion runs at a time (`CONVERTING`: one profile is one seat).
//! ORDER: the engine is asked only about files `src/formats/libre_formats.rs::engine_page_kind`
//! accepts (bytes first, then `[libre]` list, then Office fallback via
//! `src/formats/office_formats.rs::page_engine`); psd/kra/sketch/procreate/swf never reach it
//! (`src/engines/libreoffice_render/tests.rs::asks_the_engine_only_about_the_names_it_reads`).
//! Office documents arrive only when `OfficeEngine::for_document` picks `LibreOffice` (own
//! Office app absent or engine chosen); they show as `PreviewType::Document` at that kind's
//! scale/backdrop, `[libre]` files as `PreviewType::Libre`. Caller and [`request`] share the
//! one classifier (`engine_page_kind`) so a request and a wait cannot disagree.
//!
//! ORDER: the preview loop calls [`request`] (returns at once) and polls [`rendered_page`] /
//! [`refused`] while the conversion runs on `WORKER` (`src/engines/supervisor.rs::Worker`,
//! one-slot newest-wins). Nothing on the drawing/loader side converts:
//! `src/ui/preview_window/load.rs` and `src/ui/preview_window/load_dispatch.rs` only read a
//! landed page.
//!
//! Give-up: filters can spin forever (measured on a Flash file: one core, no page past every
//! bound). A conversion past `engine_give_up()` is ended from both sides: the engine thread
//! gives up while waiting ([`convert_attempt`], [`wait_for_a_conversion`]), and [`schedule`]
//! calls [`end_hung_engine`] before queueing anything new. The document is refused
//! (`document_cache::refuse`) so the launch is not paid again until the mark ages out
//! (`REFUSAL_TTL` in `src/engines/document_cache.rs`), and a waiting hover sees [`refused`].
//!
//! Kept engine (`AppConfig::office_engine_idle`, tray `Engine -> Office Engine TTL`, shared
//! with `src/engines/office_render/engines.rs::engine_idle`): an engine start costs seconds,
//! so a headless instance holding this app's stub ODT (`HOLDER_DOCUMENT`) is kept; a
//! `--convert-to` issued beside it with the same `-env:UserInstallation` is handed to that
//! instance and the spawned launcher does no work and exits (measured: 1.2 s cold vs 0.6 s
//! handed to a kept engine). GOTCHA: started with `--accept` (UNO socket), or with
//! `--invisible` and no document, the instance either takes no work or is evicted by the next
//! launch (both measured) — holding a document open is what makes it a running instance.
//! It costs a few hundred MB until the TTL expires (`Away` = AFK clock + per-engine cap,
//! `Seconds(n)`, `Indefinite`); `Never (0 seconds)` (`EngineIdle::Seconds(0)`) keeps no engine
//! (one launch per document).
//!
//! INVARIANT: nothing launches ahead of a document; a hover answered from the page cache, or
//! for a kind the engine does not read, starts no engine.

use crate::config::config::{engine_give_up, AppConfig, EngineIdle, OfficeEngine};
use crate::engines::document_cache::{self, Page, PageKind};
use crate::engines::supervisor::{self, Adapter, Worker};
use crate::CONFIG;
use directories::BaseDirs;
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::process::Stdio;
use std::sync::Mutex;
use std::time::{Duration, Instant};

/// Poll interval for every give-up wait in this module (`supervisor::wait` in [`convert_attempt`]
/// and [`wait_for_a_conversion`]).
const CONVERSION_POLL: Duration = Duration::from_millis(100);

/// Idle-hook wake interval while a kept engine is alive and its TTL can expire; the TTL and
/// AFK timer are read live, so a kept engine's clocks are checked at this cadence.
const KEPT_IDLE_TICK: Duration = Duration::from_secs(1);

/// Image name recorded for the launcher this module spawns (`record`/`end_recorded`, next run's
/// reaper); the give-up reaches it by recorded image + start time.
const ENGINE_IMAGE: &str = "soffice.exe";
/// Image name of the engine process that runs as a child of the launcher; it holds the document
/// and is the half a give-up has to reach (see `let_go`, `engine_child`).
const ENGINE_BIN_IMAGE: &str = "soffice.bin";

/// File name of the stub document a kept engine holds, written beside `profile/` in the
/// workspace; `HOLDER_DOCUMENT` is its content.
/// CONTRACT: one-paragraph flat OpenDocument text — the content is never read, only held open
/// so the instance is a running one that accepts `--convert-to` handoff (see module docs).
const HOLDER_NAME: &str = "holder.fodt";
/// Flat ODT stub for `HOLDER_NAME`; exact text is irrelevant.
const HOLDER_DOCUMENT: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8"?>"#,
    r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
    r#"office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">"#,
    r#"<office:body><office:text><text:p>rust-hover-preview</text:p></office:text></office:body>"#,
    r#"</office:document>"#,
);

/// Bound on waiting for a kept engine to open its holder document.
/// WHY: a `--convert-to` issued before the lock file exists starts a second engine beside the
/// first (measured) — the one thing keeping an engine is not for. A dead engine fails the first
/// poll in `wait_until_ready_for` instead of waiting out this bound.
const READY_WAIT: Duration = Duration::from_secs(3);
/// Poll interval for `wait_until_ready_for`.
const READY_POLL: Duration = Duration::from_millis(50);

/// Detected LibreOffice program: the two standard Program Files installs, then a portable copy
/// at `<config.ini folder>/libreoffice/program/soffice.exe`; `None` if none is a file.
///
/// WHY asked fresh on every call (no install cache): callers ask whether the engine is here
/// now — settings reload validation, tray detected-row grey-out — and three `is_file` checks
/// cost nothing beside a hover. The command-line Office engines ask fresh the same way
/// (`src/engines/cli_office_render.rs::candidates`).
fn soffice() -> Option<PathBuf> {
    for candidate in [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ] {
        let path = Path::new(candidate);
        if path.is_file() {
            return Some(path.to_path_buf());
        }
    }

    let portable = AppConfig::config_path()?
        .parent()?
        .join("libreoffice")
        .join("program")
        .join("soffice.exe");

    portable.is_file().then_some(portable)
}

/// This engine's workspace: `profile/` (LibreOffice UserInstallation), `holder.fodt` (stub a
/// kept instance holds) and `stage/` (per-conversion scratch).
///
/// Location: `<portable data_root>/libreoffice` in a portable run (`src/paths.rs::data_root`),
/// else `%LOCALAPPDATA%\rust-hover-preview\libreoffice` — beside the browser profiles
/// (`src/engines/webview_preview/environment.rs::profile_root`) and engine process records
/// (`src/app/engine_processes.rs::state_folder`), NOT the temp page cache
/// (`src/engines/document_cache.rs::temp_folder`). `stage/` is wiped before every conversion
/// ([`convert`]); the only persistent file is the holder stub.
fn workspace() -> Option<PathBuf> {
    if let Some(portable) = crate::paths::data_root() {
        return Some(portable.join("libreoffice"));
    }
    Some(
        BaseDirs::new()?
            .data_local_dir()
            .join("rust-hover-preview")
            .join("libreoffice"),
    )
}

/// Program to run under `config`: `config.libreoffice_path` when set and still a file, else
/// the detected install ([`soffice`]), else `None`.
/// WHY pointed-at path: installs outside the detected folders (custom location, or a portable
/// copy not beside `config.ini`).
pub fn program_in(config: &AppConfig) -> Option<PathBuf> {
    let pointed = config.libreoffice_path.trim();
    if !pointed.is_empty() {
        let path = PathBuf::from(pointed);
        if path.is_file() {
            return Some(path);
        }
    }

    detected_program()
}

/// Detected install only, ignoring `config.libreoffice_path`: what the tray's detected row
/// shows and what a missing pointed-at path falls back to.
pub fn detected_program() -> Option<PathBuf> {
    soffice()
}

/// [`program_in`] under the live `CONFIG` (no configuration in hand).
pub fn program() -> Option<PathBuf> {
    CONFIG.lock().ok().and_then(|config| program_in(&config))
}

/// Whether an engine is installed to render these documents with.
pub fn available() -> bool {
    CONFIG
        .lock()
        .ok()
        .is_some_and(|config| available_in(&config))
}

/// [`available`] under a caller-supplied `config`.
/// WHY: callers already hold the `CONFIG` lock — `src/formats/office_formats.rs::page_engine`
/// via `OfficeEngine::available_for`, and `src/formats/routing/readers.rs::readers_for` — and
/// calling [`available`] would re-lock the non-reentrant mutex and deadlock. Same pattern:
/// `src/engines/cli_office_render.rs::available_in`, `src/formats/f3d_render.rs::available_in`.
pub fn available_in(config: &AppConfig) -> bool {
    program_in(config).is_some()
}

/// Whether a hover asks for the whole document in one conversion instead of the ranged first
/// page: true when a fresh pin of it would start in Full Mode
/// (`src/config/config/app_config.rs::AppConfig::pinned_document_starts_full`). The whole PDF
/// then serves both: the hover draws page 1 from it and the pin opens the same artifact with
/// no second launch.
///
/// Office documents condensing covers are excluded by [`hover_asks_whole_for`]: their hover is
/// the condensed first page and a Full Mode pin commissions the whole document on take-up;
/// asking whole here would bypass condensing and make every hover pay for all pages.
fn hover_asks_whole_in(config: &AppConfig) -> bool {
    config.pinned_document_starts_full()
}

/// [`hover_asks_whole_in`] for `path`: never true for an Office family
/// `src/engines/office_condense/mod.rs::family_of` handles.
fn hover_asks_whole_for(config: &AppConfig, path: &Path) -> bool {
    hover_asks_whole_in(config) && crate::engines::office_condense::family_of(path).is_none()
}

/// [`hover_asks_whole_for`] under the live `CONFIG` (false if the lock is poisoned).
fn hover_asks_whole(path: &Path) -> bool {
    CONFIG
        .lock()
        .map(|config| hover_asks_whole_for(&config, path))
        .unwrap_or(false)
}

/// Page already drawn for this version of `path`, if usable: the hover's ranged first page
/// (`OfficeEngine::LibreOffice` key), else the whole-document artifact
/// (`document_cache::whole_engine` key) as a stand-in for the hover page (a whole-hover keeps
/// only that artifact).
/// CONTRACT: no launch and no wait — only asks `src/engines/document_cache.rs::page` and checks
/// the `%PDF-` header ([`usable`]); a waiting hover polls this until a page or refusal lands.
pub fn rendered_page(path: &Path) -> Option<PathBuf> {
    if let Some(page) = document_cache::page(path, OfficeEngine::LibreOffice.as_str()) {
        if usable(&page) {
            return Some(page.path);
        }
    }

    if let Some(page) = document_cache::page(
        path,
        &document_cache::whole_engine(OfficeEngine::LibreOffice.as_str()),
    ) {
        if usable(&page) {
            return Some(page.path);
        }
    }

    None
}

/// Usable whole-document artifact for this version of `path` (`-full` key, see
/// `document_cache::whole_engine`): what a pin opens in the PDF viewer.
pub fn whole_rendered_page(path: &Path) -> Option<PathBuf> {
    let page = document_cache::page(
        path,
        &document_cache::whole_engine(OfficeEngine::LibreOffice.as_str()),
    )?;

    usable(&page).then_some(page.path)
}

/// Whether this version of `path` is turned down under `config` (no usable page and no
/// conversion coming): tells a waiting hover to drop its spinner and prevents paying for the
/// launch again. Marks age out (`src/engines/document_cache.rs::refused`), so a file that was
/// locked/half-copied/filter-installing is retried later.
///
/// CONTRACT: false when [`rendered_page`] is usable. Otherwise: first-page refusal mark, or
/// with whole-hover ([`hover_asks_whole_for`]) BOTH the whole mark and the first-page mark —
/// a whole refusal alone still leaves the first-page fallback ([`rendered_whole_for_hover`]),
/// and a first-page success answers the hover.
pub fn refused_in(config: &AppConfig, path: &Path) -> bool {
    if rendered_page(path).is_some() {
        return false;
    }

    let first_page_turned_down = document_cache::refused(path, OfficeEngine::LibreOffice.as_str());
    if hover_asks_whole_for(config, path) {
        first_page_turned_down && whole_refused(path)
    } else {
        first_page_turned_down
    }
}

/// [`refused_in`] under the live `CONFIG`; on lock poison falls back to the first-page refusal
/// mark only.
pub fn refused(path: &Path) -> bool {
    match CONFIG.lock() {
        Ok(config) => refused_in(&config, path),
        Err(_) => document_cache::refused(path, OfficeEngine::LibreOffice.as_str()),
    }
}

/// Whether the whole-document artifact was refused for this version of `path`; a pin reads it
/// as the whole conversion not coming and keeps the hover page it has
/// (`src/engines/pdf_viewer.rs::whole_pdf_is_owed`).
pub fn whole_refused(path: &Path) -> bool {
    document_cache::refused(
        path,
        &document_cache::whole_engine(OfficeEngine::LibreOffice.as_str()),
    )
}

/// Queue a conversion for `path`; returns immediately, answers nothing.
/// ORDER: whole-document one-conversion hover ([`hover_asks_whole_for`]) ->
/// [`request_whole_for_hover`]; otherwise ranged first page -> [`request_artifact`]`(path,
/// false)` (condensed where `office_condense` can make a copy). Callers watch
/// [`rendered_page`] and [`refused`] for the outcome.
pub fn request(path: &Path) {
    if hover_asks_whole(path) {
        request_whole_for_hover(path);
    } else {
        request_artifact(path, false);
    }
}

/// Queue the whole-document conversion for a hover that asks whole ([`hover_asks_whole_in`]);
/// re-checks the `engine_page_kind` gate, availability, existing page and refusal first.
fn request_whole_for_hover(path: &Path) {
    if !crate::formats::libre_formats::engine_page_kind(path).is_some() || !available() {
        return;
    }
    if rendered_page(path).is_some() || refused(path) {
        return;
    }

    schedule(path, |document| {
        rendered_whole_for_hover(document);
    });
}

/// Queue the whole-document artifact for a pin (`-full` key, see [`whole_rendered_page`]).
pub fn request_whole(path: &Path) {
    request_artifact(path, true);
}

/// Queue either artifact (`whole` selects `-full`); skips when `engine_page_kind` returns
/// `None`, the engine is unavailable, the artifact is kept, or its refusal mark stands.
fn request_artifact(path: &Path, whole: bool) {
    if !crate::formats::libre_formats::engine_page_kind(path).is_some() || !available() {
        return;
    }
    let kept = if whole {
        whole_rendered_page(path)
    } else {
        rendered_page(path)
    };
    let turned_down = if whole {
        whole_refused(path)
    } else {
        refused(path)
    };
    if kept.is_some() || turned_down {
        return;
    }

    schedule(path, move |document| {
        rendered(document, whole);
    });
}

/// Put one conversion of `path` on `WORKER`.
///
/// ORDER: [`end_hung_engine`] first, freeing the seat/core of an engine stuck past any
/// conversion time before this request queues. CONTRACT: a request for the document already in
/// flight (`supervisor::running_source`) is dropped; otherwise `WORKER` is one-slot
/// newest-wins (`src/engines/supervisor.rs::Worker::request`) — the newest hover replaces a
/// waiting one.
fn schedule(path: &Path, work: impl FnOnce(&Path) + Send + 'static) {
    end_hung_engine();

    if supervisor::running_source(Adapter::LibreOffice).as_deref() == Some(path) {
        return;
    }

    let document = path.to_path_buf();
    WORKER.request(move || {
        // Whatever the engine answers — a page or none — the outcome lands in the document
        // cache folder the waiting hover polls. Panic containment is duplicated in
        // `Worker::run` (`src/engines/supervisor.rs`): one document's failure stays that
        // document's and the worker thread survives for later hovers.
        let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| work(&document)));
    });
}

/// Worker thread and one-slot newest-wins queue for conversions.
/// NOTE: the only `Adapter` whose worker passes an idle hook (`Worker::new(Some(on_idle))`);
/// the other three (`ImageMagick`, `PeaZip`, `Calibre`) and `cli_office_render` pass `None`.
static WORKER: Lazy<Worker> = Lazy::new(|| Worker::new(Some(on_idle)));

/// Worker idle hook: release an expired kept engine, then say when to look again.
/// ORDER: `Worker::next` calls this right after the slot is found empty (not when a wait times
/// out). A request arriving concurrently with TTL expiry may find the engine already released —
/// acceptable: the request wakes the worker and a hover is asking for it.
/// CONTRACT: `Some(KEPT_IDLE_TICK)` only while a kept engine runs and `kept_idle()` is `Away`
/// or `Seconds(n)`; `None` (wait on the slot alone) when none is kept or `Indefinite`.
fn on_idle() -> Option<Duration> {
    let_go_if_expired();

    kept_pid()?;
    match kept_idle()? {
        EngineIdle::Indefinite => None,
        EngineIdle::Away | EngineIdle::Seconds(_) => Some(KEPT_IDLE_TICK),
    }
}

/// End an in-flight run that has outrun `engine_give_up()` from the requesting side.
///
/// ORDER: called by [`schedule`] before queueing new work. When `supervisor::hung` names an
/// in-flight launcher: `let_go()` first (clears `KEPT`, ends the kept engine child and its
/// launcher), then `end_the_engine_behind(pid)` (descendants of the hung launcher) and
/// `terminate_owned(pid)` (verified launcher; forgets its record once gone).
///
/// WHY not `supervisor::end_hung`: a `--convert-to` handed to a kept instance runs inside that
/// instance, so killing only the spawned launcher would leave the kept engine spinning on the
/// document with the seat still held. Letting the kept engine go is also what tells the next
/// document it starts on a fresh engine. The engine thread holds the same bound from the inside
/// ([`convert_attempt`], [`wait_for_a_conversion`]); either side ends the run, and the thread
/// marks the document refused so a waiting hover sees [`refused`].
fn end_hung_engine() {
    if let Some(pid) = supervisor::hung(Adapter::LibreOffice, engine_give_up()) {
        let_go();

        // ORDER: engine child first (holds the document and the core), then the launcher
        // (recorded process); terminate_owned verifies by image + start time and drops the
        // record only once the process is confirmed gone.
        end_the_engine_behind(pid);
        crate::app::engine_processes::terminate_owned(pid);
    }
}

/// Kept launcher PID (the recorded process `let_go` ends after its engine child) and the
/// timestamp the idle clock counts from (`touch_engine`).
struct Kept {
    pid: u32,
    idle_since: Instant,
}

static KEPT: Lazy<Mutex<Option<Kept>>> = Lazy::new(|| Mutex::new(None));

/// LibreOffice profile URL for this workspace: `file:///<workspace>/profile` with `\` -> `/`.
/// CONTRACT: `start_kept_engine` and `convert_attempt` must pass the identical string via
/// `-env:UserInstallation=`; a `--convert-to` only hands work to the kept instance when the
/// profile matches character for character. Isolated from the user's own LibreOffice.
fn profile_url(folder: &Path) -> String {
    let profile = folder.join("profile");
    format!("file:///{}", profile.to_string_lossy().replace('\\', "/"))
}

/// Path to the holder stub, creating the workspace and writing the stub when absent.
/// GOTCHA: never rewritten while present — changing a file under an open document triggers a
/// reload offer in the engine.
fn holder_document() -> Option<PathBuf> {
    let folder = workspace()?;
    std::fs::create_dir_all(&folder).ok()?;

    let holder = folder.join(HOLDER_NAME);
    if !holder.is_file() {
        write_holder(&holder)?;
    }

    Some(holder)
}

/// Write `HOLDER_DOCUMENT` to `holder` (overwrite).
fn write_holder(holder: &Path) -> Option<()> {
    std::fs::write(holder, HOLDER_DOCUMENT).ok()
}

/// LibreOffice lock file beside `document`: `.~lock.<file name>#`; its presence means an engine
/// has the document open (used as the kept engine's ready signal).
fn lock_file(document: &Path) -> PathBuf {
    let name = document
        .file_name()
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_default();

    document.with_file_name(format!(".~lock.{name}#"))
}

/// Kept-engine TTL setting, or `None` for `Never (0 seconds)` (`EngineIdle::Seconds(0)`: no
/// kept engine, one launch per document).
///
/// Reads `AppConfig::office_engine_idle`, shared with the Microsoft Office tier
/// (`src/engines/office_render/engines.rs::engine_idle`); default `EngineIdle::Away`. Expiry
/// clocks are interpreted by `src/app/afk.rs::engine_is_idle` (see [`let_go_if_expired`]).
fn kept_idle() -> Option<EngineIdle> {
    let idle = CONFIG
        .lock()
        .map(|config| config.office_engine_idle)
        .unwrap_or(EngineIdle::Away);

    (idle != EngineIdle::Seconds(0)).then_some(idle)
}

/// PID of the kept launcher while it is still running; otherwise releases it via `let_go` and
/// returns `None`, so the next document starts a fresh engine.
fn kept_pid() -> Option<u32> {
    let pid = KEPT
        .lock()
        .ok()
        .and_then(|kept| kept.as_ref().map(|kept| kept.pid))?;

    if crate::app::engine_processes::is_running(pid) {
        return Some(pid);
    }

    let_go();
    None
}

/// Test-only entry: `try_keep_engine(program).ok().flatten()`.
#[cfg(test)]
fn keep_engine(program: &Path) -> Option<u32> {
    try_keep_engine(program).ok().flatten()
}

/// Keep or start the kept engine for a conversion: `Ok(None)` when `kept_idle()` is `None` or
/// the workspace/holder/spawn is unavailable, `Ok(Some(pid))` for the running kept launcher or
/// a freshly started one, `Err(())` when `start_kept_engine` could not confirm the previous
/// engine gone — the caller must refuse the document rather than start a second engine on the
/// same profile.
fn try_keep_engine(program: &Path) -> Result<Option<u32>, ()> {
    if kept_idle().is_none() {
        return Ok(None);
    }

    if let Some(pid) = kept_pid() {
        return Ok(Some(pid));
    }

    start_kept_engine(program)
}

/// Start the kept engine holding `holder_document` (headless, own profile, null stdio) and
/// record it: `record(ENGINE_IMAGE, pid)` adopts into the job, holds in OWNED and persists it
/// for the next run's reaper. Returns the launcher pid; `Ok(None)` when workspace, holder or
/// spawn is unavailable.
fn start_kept_engine(program: &Path) -> Result<Option<u32>, ()> {
    let Some(folder) = workspace() else {
        return Ok(None);
    };
    let Some(holder) = holder_document() else {
        return Ok(None);
    };

    // ORDER: one engine per profile — end and wait for any recorded `soffice.bin` then
    // `soffice.exe` from this or an earlier run before spawning. CONTRACT: both `end_recorded`
    // results must be `true` (confirmed gone); either `false` -> `Err(())` (refuse the
    // conversion rather than share the profile). Same call the Office tier uses per family.
    let behind_gone = crate::app::engine_processes::end_recorded(ENGINE_BIN_IMAGE);
    let launcher_gone = crate::app::engine_processes::end_recorded(ENGINE_IMAGE);
    if !behind_gone || !launcher_gone {
        return Err(());
    }

    // Stale lock file from a released engine must go: `wait_until_ready_for` reads this lock
    // as "this engine has the holder open".
    std::fs::remove_file(lock_file(&holder)).ok();

    let Some(child) = supervisor::hidden_command(program)
        .arg("--headless")
        .arg("--norestore")
        .arg(format!("-env:UserInstallation={}", profile_url(&folder)))
        .arg(&holder)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .ok()
    else {
        return Ok(None);
    };

    crate::app::engine_processes::record(ENGINE_IMAGE, child.id());

    if let Ok(mut kept) = KEPT.lock() {
        *kept = Some(Kept {
            pid: child.id(),
            idle_since: Instant::now(),
        });
    }

    Ok(Some(child.id()))
}

/// Wait for the kept launcher `pid` to open its holder document (lock file appears), bounded
/// by `READY_WAIT`, and always call `track_engine_child(pid)` afterwards so the engine behind
/// the launcher is recorded for the reaper.
/// CONTRACT: the return value is readiness; the production caller ([`convert_attempt`]) ignores
/// it and issues the conversion either way (handed to the kept instance if ready, a fresh
/// launch if not).
fn wait_until_ready(pid: u32) -> bool {
    let Some(holder) = holder_document() else {
        return false;
    };

    let ready = wait_until_ready_for(pid, &holder, READY_WAIT);
    // Record the engine child whether the wait succeeded or not: it is on the machine now or
    // will be shortly, and a run that crashes leaves it for the next run's reaper.
    let _ = track_engine_child(pid);

    ready
}

/// Bounded wait for `lock_file(holder)` to exist while `pid` runs; false once the deadline
/// passes or `pid` is gone.
fn wait_until_ready_for(pid: u32, holder: &Path, bound: Duration) -> bool {
    let lock = lock_file(holder);
    let deadline = Instant::now() + bound;

    loop {
        if lock.is_file() {
            return true;
        }
        if !crate::app::engine_processes::is_running(pid) || Instant::now() >= deadline {
            return false;
        }

        std::thread::sleep(READY_POLL);
    }
}

/// Reset the kept engine's idle clock to now (no-op when none is kept).
fn touch_engine() {
    if let Ok(mut kept) = KEPT.lock() {
        if let Some(kept) = kept.as_mut() {
            kept.idle_since = Instant::now();
        }
    }
}

/// Release the kept engine: clear `KEPT`, end both halves (engine child via
/// `end_the_engine_behind`, then launcher via `terminate_owned`), and drop the launcher's
/// record only once it is confirmed gone.
///
/// WHY both halves: ending the launcher alone was measured to leave `soffice.bin` running with
/// the document open (hundreds of MB). Only an engine this app started is in `KEPT`; a
/// user-opened LibreOffice is never touched.
fn let_go() {
    let kept = KEPT.lock().ok().and_then(|mut kept| kept.take());

    if let Some(kept) = kept {
        // ORDER: engine child first (holds the document; the setting's subject), launcher
        // second (carries the record and remains once the child is gone).
        end_the_engine_behind(kept.pid);

        let created = crate::app::engine_processes::recorded_created(kept.pid);
        crate::app::engine_processes::terminate_owned(kept.pid);

        // CONTRACT: forget a record only after the process is confirmed gone; a launcher that
        // does not answer keeps its record so `start_kept_engine` refuses a shared profile.
        if let Some(created) = created.filter(|created| *created != 0) {
            if crate::app::engine_processes::wait_until_gone(
                kept.pid,
                Some(created),
                Duration::from_secs(2),
            ) {
                crate::app::engine_processes::forget(kept.pid);
            }
        }
    }
}

/// End every descendant of `launcher` (the engine child and anything under it) and drop their
/// records: deepest first, each verified by its own image and start time (`>=` parent's).
///
/// `--convert-to` spawns a small launcher whose child holds the document; `let_go` also calls
/// this with the kept launcher's own pid to end the engine it holds. `descendants_of` is keyed
/// by parent, so ending a `--convert-to` launcher never reaches the kept instance's engine (a
/// child of a different launcher). Each record is forgotten only once `wait_until_gone` confirms
/// exit.
fn end_the_engine_behind(launcher: u32) {
    let root_created = crate::app::engine_processes::process_created(launcher)
        .or_else(|| crate::app::engine_processes::recorded_created(launcher))
        .unwrap_or(0);
    let descendants = crate::app::engine_processes::descendants_of(launcher, root_created);

    // Deepest first, verified by own image and start time (>= parent's). Reaches an
    // `oosplash.exe` wrapper, a nested `soffice.bin`, and anything else the tree started.
    for fact in &descendants {
        crate::app::engine_processes::terminate_verified(fact.pid, &fact.image, Some(fact.created));
    }

    // CONTRACT: drop a descendant's record only once it is confirmed gone.
    let deadline = Instant::now() + Duration::from_secs(2);
    for fact in &descendants {
        let left = deadline.saturating_duration_since(Instant::now());
        if crate::app::engine_processes::wait_until_gone(fact.pid, Some(fact.created), left) {
            crate::app::engine_processes::forget(fact.pid);
        }
    }
}

/// PID of the `soffice.bin` child of `launcher` (the engine holding the document and the
/// instance a conversion is handed to), if present.
fn engine_child(launcher: u32) -> Option<u32> {
    crate::app::engine_processes::processes_named_by_parent(ENGINE_BIN_IMAGE, launcher)
        .first()
        .copied()
}

/// Record the `soffice.bin` child of `launcher` under `ENGINE_BIN_IMAGE` (same OWNED record /
/// state file as the launcher) so a crash or kill leaves it for the next run's reaper. Called
/// by `wait_until_ready` and `wait_for_a_conversion`.
fn track_engine_child(launcher: u32) -> Option<u32> {
    let pid = engine_child(launcher)?;
    crate::app::engine_processes::record(ENGINE_BIN_IMAGE, pid);
    Some(pid)
}

/// Whether the kept engine expires now: `src/app/afk.rs::engine_is_idle(idle, idle_for)` AND
/// not spared by an on-screen local preview when `idle == EngineIdle::Away`.
/// CONTRACT: `Away` expires on the AFK run clock OR per-engine `idle_for >= afk_timer` (both
/// clocks) but is spared while this process's hover/pin shows a LibreOffice-drawn document;
/// `Seconds(n)` expires at `idle_for >= n`; `Indefinite` never.
fn the_kept_engine_is_let_go(idle: EngineIdle, idle_for: Duration) -> bool {
    crate::app::afk::engine_is_idle(idle, idle_for)
        && !(idle == EngineIdle::Away && local_preview_uses_libreoffice())
}

/// Whether this process's own hover or pin is showing a document LibreOffice draws.
/// INVARIANT: this process's previews only (`src/ui/preview_window/requests.rs::a_local_preview_shows`),
/// so a detached pin window spares its own process's engine and never another process's.
fn local_preview_uses_libreoffice() -> bool {
    crate::ui::preview_window::a_local_preview_shows(crate::ui::preview_window::libreoffice_draws)
}

/// Release the kept engine once its TTL expires; the worker's idle hook calls this about once
/// a second while a kept engine exists.
/// CONTRACT: `kept_idle() == None` (`Never (0 seconds)`, `EngineIdle::Seconds(0)`) releases any
/// running kept engine immediately. Otherwise expiry is [`the_kept_engine_is_let_go`]:
/// `Away` = AFK run clock OR per-engine idle >= AFK timer (per-engine cap: hovering unrelated
/// files does not keep it warm forever), spared while a local hover/pin shows a LibreOffice
/// document; `Seconds(n)` = n seconds after the last page (`touch_engine`); `Indefinite` never.
fn let_go_if_expired() {
    let Some(idle) = kept_idle() else {
        let_go();
        return;
    };

    let idle_for = KEPT
        .lock()
        .ok()
        .and_then(|kept| kept.as_ref().map(|kept| kept.idle_since.elapsed()));
    let Some(idle_for) = idle_for else {
        return;
    };

    if the_kept_engine_is_let_go(idle, idle_for) {
        let_go();
    }
}

/// One-conversion hover for a LibreOffice document whose pins start in Full Mode: convert the
/// whole document first (`-full` key; serves as hover page and pin artifact). If the whole
/// conversion fails, mark it refused and fall back to the ranged first page under the engine's
/// own key — a whole refusal alone never blanks a hover that can still draw page 1. A pin
/// reads `whole_refused` via `src/engines/pdf_viewer.rs::whole_pdf_is_owed` and keeps the
/// hover page.
fn rendered_whole_for_hover(path: &Path) -> Option<PathBuf> {
    if let Some(kept) = rendered_page(path) {
        return Some(kept);
    }
    let whole_turned_down = || whole_refused(path);
    let both_turned_down =
        || document_cache::refused(path, OfficeEngine::LibreOffice.as_str()) && whole_turned_down();
    if both_turned_down() {
        return None;
    }

    let program = program()?;

    // ORDER: end a hung in-flight run first, then hold `CONVERTING` (one LibreOffice per
    // profile seat) across the conversions below; re-check kept/refused after taking the seat.
    end_hung_engine();

    let _seat = CONVERTING.lock().ok()?;
    if let Some(kept) = rendered_page(path) {
        return Some(kept);
    }
    if both_turned_down() {
        return None;
    }

    if !whole_turned_down() {
        if let Some(page) = convert(&program, path, true) {
            return Some(page.path);
        }
        document_cache::refuse(path, &artifact_engine(true));
    }

    if !document_cache::refused(path, OfficeEngine::LibreOffice.as_str()) {
        if let Some(page) = convert(&program, path, false) {
            return Some(page.path);
        }
        document_cache::refuse(path, &artifact_engine(false));
    }

    None
}

/// Convert when no page is kept yet, keeping what the engine drew: `whole` selects the `-full`
/// artifact vs the hover's ranged first page. Returns the kept page path, or `None` after
/// writing a refusal mark under the same artifact ([`artifact_engine`]) so the launch is not
/// paid again; a whole refusal never marks the first page refused.
fn rendered(path: &Path, whole: bool) -> Option<PathBuf> {
    let program = program()?;
    if let Some(page) = kept_page(path, whole) {
        return Some(page);
    }
    let turned_down = if whole {
        whole_refused(path)
    } else {
        refused(path)
    };
    if turned_down {
        return None;
    }

    // ORDER: end a hung in-flight run first, then hold `CONVERTING` (one LibreOffice per
    // profile seat) across the conversion; re-check kept/refused after taking the seat.
    end_hung_engine();

    let _seat = CONVERTING.lock().ok()?;
    if let Some(page) = kept_page(path, whole) {
        return Some(page);
    }
    let turned_down = if whole {
        whole_refused(path)
    } else {
        refused(path)
    };
    if turned_down {
        return None;
    }

    let Some(page) = convert(&program, path, whole) else {
        // Engine could not draw this document: mark it refused under the artifact it failed
        // for, where the page would have been, so it is not asked again until the mark ages out.
        document_cache::refuse(path, &artifact_engine(whole));
        return None;
    };

    Some(page.path)
}

/// The name the artifact drawn for `whole` is kept under (see `document_cache::whole_engine`).
fn artifact_engine(whole: bool) -> String {
    if whole {
        document_cache::whole_engine(OfficeEngine::LibreOffice.as_str())
    } else {
        OfficeEngine::LibreOffice.as_str().to_owned()
    }
}

/// Kept page for this version of `path` under the `whole` artifact, if present and `%PDF-`
/// usable. CONTRACT: the header check is enough — a file this app wrote that is not a PDF is
/// not a page; no re-conversion here.
fn kept_page(path: &Path, whole: bool) -> Option<PathBuf> {
    let page = document_cache::page(path, &artifact_engine(whole))?;

    usable(&page).then_some(page.path)
}

/// Whether the kept page file exists, opens, and starts with `%PDF-`.
fn usable(page: &Page) -> bool {
    let Ok(mut file) = std::fs::File::open(&page.path) else {
        return false;
    };
    let mut header = [0u8; 5];
    std::io::Read::read_exact(&mut file, &mut header).is_ok() && &header == b"%PDF-"
}

/// `--convert-to` filter: whole document when `whole`, else page 1 only (a hover shows one
/// page; laying out the rest of a large document is wait the hover pays for nothing).
///
/// GOTCHA: the typed-JSON option form is required (`{"PageRange":{"type":"string",...}}`);
/// plain `{"PageRange":"1"}` and `PageRange=1` are silently ignored and convert everything.
/// One filter for every family: `draw_pdf_Export` with PageRange gives the same first page as
/// `calc_pdf_Export` on a workbook (verified against a two-sheet one).
fn convert_filter(whole: bool) -> &'static str {
    if whole {
        "pdf:draw_pdf_Export"
    } else {
        "pdf:draw_pdf_Export:{\"PageRange\":{\"type\":\"string\",\"value\":\"1\"}}"
    }
}

/// Run a conversion and keep the result: headless, own profile (`profile_url`), bounded wait
/// ([`convert_attempt`]). A hover first page is drawn from a condensed first-pages copy of an
/// Office document when `src/engines/office_condense/mod.rs::prepare_for_request` can make
/// one; a whole conversion (`whole`) always uses the original. `source` remains the identity
/// in the in-flight record, cache key, refusal and page storage — only the engine's input
/// argument changes.
fn convert(program: &Path, source: &Path, whole: bool) -> Option<Page> {
    let folder = workspace()?;
    let stage = folder.join("stage");
    // Stage folder is scratch: wipe anything left by a previous run; the engine names its
    // output `<input stem>.pdf` and only this conversion's file is read.
    std::fs::remove_dir_all(&stage).ok();
    std::fs::create_dir_all(&stage).ok()?;
    let _stage_guard = supervisor::TempDirGuard::new(stage.clone());

    let condensed = crate::engines::office_condense::family_of(source).and_then(|family| {
        crate::engines::office_condense::prepare_for_request(source, family, &stage, whole)
    });
    let mut condensed_guard = condensed
        .as_ref()
        .map(|path| supervisor::TempFileGuard::new(path.clone()));

    let mut page = convert_attempt(
        program,
        condensed.as_deref().unwrap_or(source),
        source,
        whole,
        &folder,
        &stage,
    );

    // A condensed copy the engine rejects is this attempt's failure, not the document's:
    // retry with the original source before marking anything refused.
    if page.is_none() && condensed.is_some() {
        drop(condensed_guard.take());
        std::fs::remove_dir_all(&stage).ok();
        std::fs::create_dir_all(&stage).ok()?;
        page = convert_attempt(program, source, source, whole, &folder, &stage);
    }

    let page = page?;
    document_cache::store(source, &artifact_engine(whole), PageKind::Pdf, &page)
}

/// One engine run for `input`, with `source` as the document recorded in flight
/// (`supervisor::begin`). `input` is `source` or its condensed hover copy.
fn convert_attempt(
    program: &Path,
    input: &Path,
    source: &Path,
    whole: bool,
    folder: &Path,
    stage: &Path,
) -> Option<Vec<u8>> {
    let profile_url = profile_url(folder);

    // Kept-engine handoff: when a kept engine is running, the `--convert-to` launcher below
    // hands the job to it instead of starting a second engine (same profile URL). Wait until
    // the kept engine has its holder open first, so the conversion is not a second instance's.
    let kept_engine = match try_keep_engine(program) {
        Ok(kept_engine) => kept_engine,
        // `Err(())`: kept engine requested but the old engine is not confirmed gone — refuse
        // this document (a second engine/converter on the profile violates one-per-profile).
        Err(()) => return None,
    };
    if let Some(pid) = kept_engine {
        wait_until_ready(pid);
    }

    let mut child = supervisor::hidden_command(program)
        .arg("--headless")
        .arg("--norestore")
        .arg(format!("-env:UserInstallation={profile_url}"))
        .arg("--convert-to")
        .arg(convert_filter(whole))
        .arg("--outdir")
        .arg(stage)
        .arg(input)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .ok()?;

    // Record the launcher: adopted into the job, held in OWNED and persisted so the next run's
    // reaper answers for a run that never ended it; give-up terminates it by recorded image+id.
    crate::app::engine_processes::record(ENGINE_IMAGE, child.id());

    // Publish the in-flight run so other threads can detect a hung conversion
    // (`supervisor::hung`) and end it on request.
    supervisor::begin(Adapter::LibreOffice, source, child.id());

    // Bound: the same `engine_give_up()` every adapter uses; time is what separates a slow
    // document from a stopped engine. With a kept engine the work runs inside the kept instance
    // and the spawned launcher exits with no work, so timing out means `let_go()` on the kept
    // engine. Without one, the launcher's own child is the engine: `wait_for_a_conversion`
    // tracks it and ends the launcher's tree on timeout.
    let (drawn, engine) = match kept_engine {
        Some(_) => {
            let drew = supervisor::wait(&mut child, engine_give_up(), CONVERSION_POLL);
            if drew.is_none() {
                // Timed out waiting on a kept engine: release it directly rather than leaving it
                // spinning on the same document (the launcher's descendants were already ended
                // by `supervisor::wait`).
                let_go();
            }
            (drew.is_some(), None)
        }
        None => wait_for_a_conversion(&mut child, engine_give_up()),
    };

    supervisor::stop(Adapter::LibreOffice);
    crate::app::engine_processes::forget(child.id());
    if let Some(engine) = engine {
        if !crate::app::engine_processes::is_running(engine) {
            crate::app::engine_processes::forget(engine);
        }
    }

    // Whatever the engine made of the document, its idle clock starts here.
    touch_engine();

    if !drawn {
        return None;
    }

    // The engine names its output after the input stem, keeping dots: `drawing.v2.cdr` ->
    // `drawing.v2.pdf` in `stage`. Read within the decode budget; a file without the `%PDF-`
    // header is not a page.
    let stem = input.file_stem()?;
    let written =
        supervisor::TempFileGuard::new(stage.join(format!("{}.pdf", stem.to_string_lossy())));
    let page = supervisor::read_file_within_budget(
        written.path(),
        crate::config::config::decode_budget_bytes(),
    )?;
    if !page.starts_with(b"%PDF-") {
        return None;
    }

    Some(page)
}

/// Wait for a one-off conversion while tracking the engine child; on give-up end the launcher's
/// descendants and then the launcher.
///
/// `src/engines/supervisor.rs::wait` also ends descendants on give-up (`end_descendants`), but
/// neither records the child for the reaper nor forgets ended records. This loop polls
/// `track_engine_child(launcher)` so a run that dies leaves `soffice.bin` recorded, and on
/// timeout ends descendants via `end_the_engine_behind` (verified + waits + forgets) before
/// killing and reaping the launcher. Returns `(drew, engine_pid)`; the caller forgets
/// `engine_pid`'s record when it is no longer running.
fn wait_for_a_conversion(
    child: &mut std::process::Child,
    give_up: Duration,
) -> (bool, Option<u32>) {
    let launcher = child.id();
    let deadline = Instant::now() + give_up;
    let mut engine = None;

    loop {
        if engine.is_none() {
            engine = track_engine_child(launcher);
        }
        match child.try_wait() {
            Ok(Some(_)) => return (true, engine),
            Ok(None) if Instant::now() < deadline => std::thread::sleep(CONVERSION_POLL),
            _ => {
                end_the_engine_behind(launcher);
                let _ = child.kill();
                let _ = child.wait();
                return (false, engine);
            }
        }
    }
}

/// One conversion at a time (one LibreOffice profile = one seat); `rendered` and
/// `rendered_whole_for_hover` hold it across `convert`.
static CONVERTING: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));

/// Remove the workspace `stage/` folder left by a previous run, unless a conversion is running
/// now (`CONVERTING` held). Called from `src/engines/document_cache.rs::discard_leftovers` on the
/// tray's startup sweep.
pub(crate) fn discard_a_leftover_stage() {
    if CONVERTING.try_lock().is_err() {
        return;
    }

    let Some(folder) = workspace() else {
        return;
    };

    let _ = std::fs::remove_dir_all(folder.join("stage"));
}

#[cfg(test)]
mod tests;
