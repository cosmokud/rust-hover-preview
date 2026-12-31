//! Process ownership for everything this app starts: kill-on-close job object plus per-run disk
//! records.
//!
//! Owned processes: Office apps, the WebView2 browser (`BROWSER_IMAGE`, used by
//! `src/engines/webview_preview`, `src/engines/pdf_viewer.rs`, `src/engines/webview_host.rs`),
//! video/audio players (`ffplay`, `mpv`), and probes/helpers. Deliberate ends (idle release, player
//! stop) happen at callers; this module answers for ends the app cannot choose: Task Manager kill,
//! crash, logoff.
//!
//! - Job (`JOB`): every adopted process is assigned to a `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE` job
//!   whose handle is never closed; this process ending (however) closes the handle and the OS ends
//!   every process in the job.
//! - Disk record: each run writes `<state_folder>/<pid>.state` with lines `run <pid> <created>` and
//!   `engine <image> <pid> <created>`. `state_folder` resolves `RHP_ENGINE_STATE`, then portable
//!   `<exe-dir>/rust-hover-preview/engines`, else `%LOCALAPPDATA%\rust-hover-preview\engines`.
//!   `reap_leftovers` (startup) ends records of dead runs; live runs' files are skipped because
//!   another session is another run.
//!
//! INVARIANT: never act on a PID alone. A recorded process is ended only when image file name and
//! creation time both match (`terminate_verified`); a record with `created == 0` is never killed by
//! name. `is_running_match` treats `Some(0)` as "no time check", so callers map 0 to `None`.
//!
//! The browser (`BROWSER_IMAGE`) is the only process found by image name: as a child of a run pid
//! (`end_browsers_started_by_run` for dead runs; `end_our_browsers` for this run's own tree).
//! Another run's browsers are ended only when that run is confirmed dead.

#[cfg(test)]
use std::cell::RefCell;
use std::ffi::c_void;
use std::path::{Path, PathBuf};
use std::sync::{Mutex, MutexGuard};
use std::time::{Duration, Instant};

#[cfg(not(test))]
use directories::BaseDirs;
use once_cell::sync::Lazy;
use windows::core::PCWSTR;
use windows::Win32::Foundation::{CloseHandle, ERROR_INVALID_PARAMETER, FILETIME, HANDLE};
use windows::Win32::System::Diagnostics::ToolHelp::{
    CreateToolhelp32Snapshot, Process32FirstW, Process32NextW, PROCESSENTRY32W, TH32CS_SNAPPROCESS,
};
use windows::Win32::System::JobObjects::{
    AssignProcessToJobObject, CreateJobObjectW, JobObjectExtendedLimitInformation,
    SetInformationJobObject, JOBOBJECT_EXTENDED_LIMIT_INFORMATION,
    JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE,
};
use windows::Win32::System::Threading::{
    GetCurrentProcess, GetExitCodeProcess, GetProcessTimes, OpenProcess,
    QueryFullProcessImageNameW, TerminateProcess, PROCESS_NAME_WIN32,
    PROCESS_QUERY_LIMITED_INFORMATION, PROCESS_SET_QUOTA, PROCESS_TERMINATE,
};

/// Image name of the WebView2 browser (`msedgewebview2.exe`): the one process this module finds by
/// name rather than by record.
///
/// Recorded as an engine by `src/engines/webview_preview/host.rs` and `src/engines/pdf_viewer.rs`;
/// parent lookup in `src/engines/webview_host.rs`.
pub const BROWSER_IMAGE: &str = "msedgewebview2.exe";

/// Win32 `CREATE_NO_WINDOW` (`0x0800_0000`): start a console program with no console window.
///
/// WHY: a console program started from a windowed process (this app has no console) otherwise gets
/// a console window of its own for the launch. Applied through `hidden_command` to every engine
/// console program: `magick.exe`, `ffprobe`/`ffplay`, PeaZip, Calibre, CLI Office, and
/// `soffice --headless`. GUI programs (Office via COM, `explorer.exe`, the viewer) draw their own
/// windows and are unaffected by the flag.
pub const CREATE_NO_WINDOW: u32 = 0x0800_0000;

/// `std::process::Command` for a program that must not put a console window on screen:
/// `CREATE_NO_WINDOW` on Windows, plain `Command` elsewhere.
///
/// Used by every engine adapter via `src/engines/supervisor.rs::hidden_command`, by
/// `src/ui/preview_window/audio_engine.rs`, `src/app/hand_off.rs`, `src/app/viewer.rs`, and by
/// tests that spawn real stand-in processes (`ping.exe`).
///
/// GOTCHA: not the only spawn path. `src/app/winget.rs` uses `Command::new(comspec)` with
/// `CREATE_NEW_CONSOLE` for the visible install window, and
/// `src/ui/preview_window/custom_preview.rs::spawn_detached_normal` and
/// `src/shell/explorer_hook/arke.rs` set the same creation flag themselves on `Command::new`. A GUI
/// program given `CREATE_NO_WINDOW` still shows its own windows.
pub fn hidden_command(program: impl AsRef<std::ffi::OsStr>) -> std::process::Command {
    let mut command = std::process::Command::new(program);

    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        command.creation_flags(CREATE_NO_WINDOW);
    }

    command
}

/// Buffer size for `QueryFullProcessImageNameW`, in UTF-16 code units (MAX_PATH).
///
/// GOTCHA: a longer image path fails the query, so `image_path` answers `None` and
/// `terminate_verified` sees an image mismatch (never kills).
const MAX_IMAGE_PATH: usize = 260;

/// `GetExitCodeProcess` sentinel (259) for a process that has not exited.
const STILL_ACTIVE: u32 = 259;

/// Time a terminated process (or a whole batch in one sweep) is given to actually exit.
/// UNIT: seconds (2). One shared deadline per sweep in `end_recorded` (`false` => caller refuses to
/// start the replacement, keeping one engine per family) and in `reap_records_with` (still-running
/// records stay in the state file).
const PROCESS_GONE_WAIT: Duration = Duration::from_secs(2);

/// Poll interval for every wait loop here (`wait_until_gone`, `end_recorded`, `reap_records_with`,
/// `end_browser_tree`). UNIT: milliseconds (25).
const PROCESS_GONE_POLL: Duration = Duration::from_millis(25);

/// Time a browser tree that has been asked to end gets to actually leave; one shared deadline for
/// the whole tree. UNIT: milliseconds (500).
///
/// WHY: `terminate_verified` only requests the end, and a WebView2 profile folder still unloading
/// cannot be created over. Without the wait, a hover right after a release can fail to start an
/// environment and stand the engine down for
/// `src/engines/webview_preview/api.rs::ENGINE_RETRY_AFTER`. A browser ignoring terminate would not
/// leave on a longer wait either.
const BROWSER_GONE_WAIT: Duration = Duration::from_millis(500);

// ------------------------------------------------------------------- the job

/// Job every adopted process is placed in, or `None` when creating it failed (costs only the
/// kill-on-crash path; disk records are the other half).
///
/// INVARIANT: stored as `usize` for `static` storage and deliberately never closed. Closing the
/// handle kills every process in the job; this process ending is what closes it.
static JOB: Lazy<Option<usize>> = Lazy::new(create_job);

fn job() -> Option<HANDLE> {
    JOB.map(|handle| HANDLE(handle as *mut c_void))
}

fn create_job() -> Option<usize> {
    unsafe {
        let job = CreateJobObjectW(None, PCWSTR::null()).ok()?;

        let mut limits = JOBOBJECT_EXTENDED_LIMIT_INFORMATION::default();
        limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;

        let set = SetInformationJobObject(
            job,
            JobObjectExtendedLimitInformation,
            std::ptr::addr_of!(limits).cast(),
            std::mem::size_of::<JOBOBJECT_EXTENDED_LIMIT_INFORMATION>() as u32,
        );

        if set.is_err() {
            let _ = CloseHandle(job);
            return None;
        }

        Some(job.0 as usize)
    }
}

/// Put a process this app started in `JOB`, so whatever ends this app ends it too.
///
/// CONTRACT: best effort; returns whether `AssignProcessToJobObject` succeeded. A missing job or a
/// refusal (e.g. a process already in a non-nesting job) is silent: recorded processes fall back to
/// the disk record on the next run, unrecorded helpers just lose the kill-on-crash path. Callers
/// pass only pids this app spawned.
///
/// Adopted without a record: `src/app/viewer.rs` (the viewer child), and short-lived probes/helpers
/// (`ffprobe` and cropdetect `ffmpeg` in `src/ui/preview_window/video_probe.rs`; audio `ffprobe`
/// and gain `ffmpeg` in `src/ui/preview_window/audio_engine.rs`; `magick` conversion in
/// `src/engines/imagemagick_render.rs`; listing in `src/engines/peazip_render.rs`; bubble stream in
/// `src/ui/preview_window/bubble_stream.rs`). Recording one would be a record written and struck
/// off inside the same hover. An adopt-only engine child that hangs is still ended:
/// `src/engines/supervisor.rs::begin` captures its executable file name and start time, and
/// `end_hung` re-verifies them with `terminate_verified` (never a bare pid kill).
pub fn adopt(pid: u32) -> bool {
    let Some(job) = job() else {
        return false;
    };

    unsafe {
        let Ok(process) = OpenProcess(PROCESS_SET_QUOTA | PROCESS_TERMINATE, false, pid) else {
            return false;
        };

        let adopted = AssignProcessToJobObject(job, process).is_ok();
        let _ = CloseHandle(process);

        adopted
    }
}

// --------------------------------------------------------------- the records

/// What a recorded process is; decides which sweeps may end it.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Kind {
    /// Engine drawing for this app: ended with its tier, and by `terminate_all_owned` sweeps.
    Engine,
    /// Player a video/audio preview runs in: excluded from `terminate_all_owned`; ended by its
    /// hover ending or by the next run's reaper.
    Player,
}

/// In-memory record of one owned process: the identity re-verified before any kill.
#[derive(Clone)]
struct Owned {
    /// Executable file name only (`EXCEL.EXE`, `msedgewebview2.exe`, `ffplay.exe`); matched
    /// case-insensitively.
    image: String,
    pid: u32,
    /// Start time in FILETIME ticks (see `creation_time`); 0 when unreadable and never killed by
    /// name alone.
    created: u64,
    kind: Kind,
}

/// Process-wide list of owned processes; every access holds `owned_lock()`.
///
/// INVARIANT: a record stays until `forget` is called after the process is confirmed gone; a pid
/// from here is only trusted after `is_running_match` because pids are recycled.
static OWNED: Lazy<Mutex<Vec<Owned>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Serializes state-file writes through the `.state.tmp` sibling (and `remove_run_file`), so
/// concurrent record/forget/reap writers cannot interleave a rename or delete.
static STATE_IO: Mutex<()> = Mutex::new(());

fn owned_lock() -> MutexGuard<'static, Vec<Owned>> {
    OWNED
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
}

fn state_io_lock() -> MutexGuard<'static, ()> {
    STATE_IO
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
}

/// Serializes tests that spawn a real stand-in process (`ping.exe`), because `OWNED` is process-wide.
///
/// WHY: every engine test that needs a real process uses the same image (`ping.exe`), so tests
/// running in parallel would reap each other's stand-ins: `terminate_all_owned` ends every recorded
/// engine, including a stand-in another test is still waiting on. Held for the whole test (<1 s).
/// Used by tests in this module, `src/engines/supervisor.rs`,
/// `src/engines/imagemagick_render/tests.rs`, `src/engines/libreoffice_render/tests.rs`, and
/// `src/engines/peazip_render.rs`.
#[cfg(test)]
pub(crate) static STAND_IN: Mutex<()> = Mutex::new(());

/// Record an engine this app started: adopt into `JOB`, hold in `OWNED`, persist to the state file.
///
/// CONTRACT: ignores pid 0; a repeated call with the same identity does not rewrite the file.
pub fn record(image: &str, pid: u32) {
    record_as(Kind::Engine, image, pid);
}

/// Record the player a video/audio preview runs in (`Kind::Player`).
///
/// Callers: `src/ui/preview_window/audio_engine.rs`,
/// `src/ui/preview_window/video_playback.rs::note_player_started`,
/// `src/ui/preview_window/mpv_resident.rs`, `src/ui/preview_window/custom_preview.rs`. Written to
/// disk like an engine so a run that never ended it (kill, crash) is answered for by the next run's
/// `reap_leftovers`; the job alone misses a process the job refused. `Kind::Player` keeps it out of
/// `terminate_all_owned` and tier sweeps: only its hover ending or the next run's reaper ends a
/// player.
pub fn record_player(image: &str, pid: u32) {
    record_as(Kind::Player, image, pid);
}

/// Shared body of `record`/`record_player`: adopt, read start time (0 on failure), dedupe, persist.
fn record_as(kind: Kind, image: &str, pid: u32) {
    if pid == 0 {
        return;
    }

    adopt(pid);

    let created = creation_time(pid).unwrap_or(0);
    let mut owned = owned_lock();
    // Idempotence: compare every field the file carries (image, pid, created, kind); a repeated
    // record of the same process does not rewrite the state file. A differing record replaces the
    // pid's old entry (`owned.retain` below).
    let held = owned.iter().any(|held| {
        held.pid == pid && held.created == created && held.kind == kind && held.image == image
    });
    if held {
        return;
    }

    owned.retain(|owned| owned.pid != pid);
    owned.push(Owned {
        image: image.to_string(),
        pid,
        created,
        kind,
    });
    persist_records(&owned);
}

/// Drop `pid` from `OWNED` and rewrite the state file (delete it when nothing remains).
///
/// CONTRACT: no-op when `pid` is not held. Callers invoke once the process is confirmed gone, so
/// the file never names a released process.
pub fn forget(pid: u32) {
    let mut owned = owned_lock();
    let held_before = owned.len();
    owned.retain(|owned| owned.pid != pid);
    if owned.len() == held_before {
        return;
    }

    if owned.is_empty() {
        remove_run_file();
    } else {
        persist_records(&owned);
    }
}

/// End a recorded process (re-verified by image and start time); `true` when gone or kill requested.
///
/// CONTRACT: unrecorded `pid` => `true`. `created == 0` => never terminated, returns whether the pid
/// is already absent. Calls `terminate_verified` then `is_running_match`; `forget`s when gone;
/// returns `requested || gone`. `false` means a process still holds the pid and no kill was
/// requested/succeeded: its record stays for the caller's retry or `end_recorded`.
/// GOTCHA: adopt-only engine children (`imagemagick_render`, `peazip_render`) have no record, so
/// this is a no-op for them; `src/engines/supervisor.rs::end_hung` ends those with
/// `terminate_verified` using the identity `begin` captured instead of going through here.
pub fn terminate_owned(pid: u32) -> bool {
    let Some((image, created)) = record_of(pid) else {
        return true;
    };

    let identity = (created != 0).then_some(created);
    let requested = created != 0 && terminate_verified(pid, &image, Some(created));
    let gone = !is_running_match(pid, identity);

    if gone {
        forget(pid);
    }

    requested || gone
}

/// End every recorded engine (`Kind::Engine` only; players excluded).
///
/// Caller: `src/shell/explorer_hook/probe_trace.rs::end_engines_of_a_stalled_preview`, called from
/// `src/shell/explorer_hook/main_loop.rs` when the preview loop stopped ticking. WHY players
/// excluded: a video player is not an idle engine; its hover dismissal or the next run's reaper
/// ends it.
pub fn terminate_all_owned() {
    for pid in recorded_pids(None, Some(Kind::Engine)) {
        terminate_owned(pid);
    }
}

/// End every recorded process (engine or player) running `image`, waiting up to `PROCESS_GONE_WAIT`
/// for them to exit.
///
/// CONTRACT: `true` when no matching record is still running (also when none is held); `false` when
/// one outlasts the shared deadline. `forget`s records confirmed gone. Image match is
/// case-insensitive on file name.
///
/// Callers (`src/engines/office_render`, `src/engines/libreoffice_render.rs`) refuse to start a
/// replacement engine on `false`, keeping one engine per family/Office process count.
pub fn end_recorded(image: &str) -> bool {
    let records = recorded_records(Some(image), None);
    if records.is_empty() {
        return true;
    }

    for (_, pid, _) in &records {
        terminate_owned(*pid);
    }

    let deadline = Instant::now() + PROCESS_GONE_WAIT;
    let mut all_gone = true;
    for (_, pid, created) in &records {
        let identity = (*created != 0).then_some(*created);
        let mut gone = !is_running_match(*pid, identity);
        while !gone && Instant::now() < deadline {
            std::thread::sleep(PROCESS_GONE_POLL);
            gone = !is_running_match(*pid, identity);
        }
        if gone {
            forget(*pid);
        } else {
            all_gone = false;
        }
    }

    all_gone
}

/// Whether `pid` is a process `record_player` registered as `Kind::Player` and still runs as that
/// process (start time verified when known).
///
/// Callers: `src/ui/preview_window/pin_chrome_layout.rs::a_window_of_the_pins_own` (a player window
/// over the pin counts as the pin's own) and `src/ui/preview_window/pin_lifecycle.rs`
/// (`a_window_of_ours`, `a_foreground_to_give_back`: a player's window is the app's own and must not
/// be handed the foreground). The live check rejects a pid since recycled to another program.
pub fn holds_a_player(pid: u32) -> bool {
    if pid == 0 {
        return false;
    }

    let owned = owned_lock();
    let Some(held) = owned
        .iter()
        .find(|owned| owned.pid == pid && owned.kind == Kind::Player)
    else {
        return false;
    };
    let identity = (held.created != 0).then_some(held.created);

    is_running_match(pid, identity)
}

fn record_of(pid: u32) -> Option<(String, u64)> {
    owned_lock()
        .iter()
        .find(|owned| owned.pid == pid)
        .map(|owned| (owned.image.clone(), owned.created))
}

/// Creation tick `pid` was recorded with (0 when unreadable), or `None` when not recorded.
pub fn recorded_created(pid: u32) -> Option<u64> {
    record_of(pid).map(|(_, created)| created)
}

/// Clone held records matching `image` (case-insensitive, when `Some`) and `kind` (when `Some`),
/// as `(image, pid, created)`.
fn recorded_records(image: Option<&str>, kind: Option<Kind>) -> Vec<(String, u32, u64)> {
    owned_lock()
        .iter()
        .filter(|owned| match image {
            Some(image) => owned.image.eq_ignore_ascii_case(image),
            None => true,
        })
        .filter(|owned| kind.is_none_or(|kind| owned.kind == kind))
        .map(|owned| (owned.image.clone(), owned.pid, owned.created))
        .collect()
}

/// Pids of held records matching `image` (case-insensitive, when `Some`) and `kind` (when `Some`).
fn recorded_pids(image: Option<&str>, kind: Option<Kind>) -> Vec<u32> {
    recorded_records(image, kind)
        .into_iter()
        .map(|(_, pid, _)| pid)
        .collect()
}

// --------------------------------------------------------------- the record on disk

/// Folder holding this process's run state files (`<pid>.state`).
///
/// ORDER: `#[cfg(test)]` thread-local `TEST_FOLDER` (set by `StateFolderOfItsOwn`); then the
/// `RHP_ENGINE_STATE` env var (one folder for every thread; same idea as `RHP_WEBVIEW_PROFILE` in
/// `src/engines/webview_preview/environment.rs::user_data_folder`); then release builds:
/// `crate::paths::data_root()` (portable `<exe-dir>/rust-hover-preview`) + `engines`, else
/// `%LOCALAPPDATA%\rust-hover-preview\engines`; test builds fall back to `test_folder()`, never
/// the machine's folder (which a real run reaps).
fn state_folder() -> Option<PathBuf> {
    #[cfg(test)]
    {
        if let Some(folder) = TEST_FOLDER.with(|held| held.borrow().clone()) {
            return Some(folder);
        }
    }

    if let Some(folder) = std::env::var_os("RHP_ENGINE_STATE") {
        return Some(PathBuf::from(folder));
    }

    #[cfg(test)]
    {
        Some(test_folder())
    }

    #[cfg(not(test))]
    match crate::paths::data_root() {
        Some(portable) => Some(portable.join("engines")),
        None => Some(
            BaseDirs::new()?
                .data_local_dir()
                .join("rust-hover-preview")
                .join("engines"),
        ),
    }
}

/// Test-build fallback state folder: `%TEMP%\rust-hover-preview-tests-<pid>\engines`, never the
/// machine's real folder.
#[cfg(test)]
fn test_folder() -> PathBuf {
    std::env::temp_dir()
        .join(format!("rust-hover-preview-tests-{}", std::process::id()))
        .join("engines")
}

/// Thread-local state-folder guard for tests: points this thread at `folder` until drop.
///
/// WHY thread-local rather than the env var: `RHP_ENGINE_STATE` is one value for the whole process,
/// so a parallel test recording a player (`record_player`, e.g. the pin film host tests in
/// `src/ui/preview_window/tests/pin_film_host_window.rs`, or a test-build noted player through
/// `note_player_started` in `src/ui/preview_window/video_playback.rs`) wrote into the folder whose
/// file was just proved absent in
/// `src/app/engine_processes.rs::tests::state_files_are_rewritten_and_removed_as_records_come_and_go`.
/// `TEST_FOLDER` is per thread, so another test's record cannot reach this test's folder.
///
/// XREF: `ConfigFolderOfItsOwn` (`src/config/config/settings_io.rs`) is process-wide with a turn,
/// because the tests that read that folder all take the turn.
#[cfg(test)]
struct StateFolderOfItsOwn {
    /// Thread-local folder that was standing before this guard; restored on drop.
    previous: Option<PathBuf>,
}

#[cfg(test)]
impl StateFolderOfItsOwn {
    /// Point this thread's state folder at `folder`; the guard restores the previous value on drop.
    fn stood_at(folder: PathBuf) -> Self {
        let previous = TEST_FOLDER.with(|held| held.replace(Some(folder)));

        Self { previous }
    }
}

#[cfg(test)]
impl Drop for StateFolderOfItsOwn {
    fn drop(&mut self) {
        TEST_FOLDER.with(|held| *held.borrow_mut() = self.previous.take());
    }
}

#[cfg(test)]
thread_local! {
    /// State-folder override for the current test thread; `None` outside a `StateFolderOfItsOwn`.
    static TEST_FOLDER: RefCell<Option<PathBuf>> = const { RefCell::new(None) };
}

/// This run's state file: `<state_folder>/<this pid>.state`.
fn run_file() -> Option<PathBuf> {
    run_file_for(std::process::id())
}

/// State file of a given run: `<state_folder>/<run_pid>.state`; `None` without a state folder.
fn run_file_for(run_pid: u32) -> Option<PathBuf> {
    Some(state_folder()?.join(format!("{run_pid}.state")))
}

/// Persist `owned` to this run's state file, whole (best effort; no-op without a state folder).
///
/// WIRE FORMAT: `run <this-pid> <creation_time_self>` then one `engine <image> <pid> <created>` per
/// record. GOTCHA: `Kind` is not persisted; a player record is written as an `engine` line and a
/// dead run's reaped player is therefore treated as an engine (which is why `record_player` relies
/// on the next run's reaper).
///
/// Atomic via `write_state_file_atomic`, so a reaper never reads a half-written file. A process
/// spawned but not yet recorded is simply absent, as it would be after a crash.
fn persist_records(owned: &[Owned]) {
    let Some(path) = run_file() else {
        return;
    };

    let mut text = format!("run {} {}\n", std::process::id(), creation_time_self());
    for owned in owned.iter() {
        text.push_str(&format!(
            "engine {} {} {}\n",
            owned.image, owned.pid, owned.created
        ));
    }

    write_state_file_atomic(&path, &text);
}

/// Write `text` to `path` atomically: create parent dirs, write sibling `<run>.state.tmp`, rename
/// over `path`, under `state_io_lock`. Returns false on any failure (temp file removed).
fn write_state_file_atomic(path: &Path, text: &str) -> bool {
    let _io = state_io_lock();
    let Some(folder) = path.parent() else {
        return false;
    };

    if std::fs::create_dir_all(folder).is_err() {
        return false;
    }

    let temporary = path.with_extension("state.tmp");
    let written = std::fs::write(&temporary, text).is_ok();
    let renamed = written && std::fs::rename(&temporary, path).is_ok();
    if !renamed {
        let _ = std::fs::remove_file(&temporary);
    }

    renamed
}

/// Delete this run's state file and its `.state.tmp` sibling, under `state_io_lock`.
fn remove_run_file() {
    let _io = state_io_lock();
    if let Some(path) = run_file() {
        let _ = std::fs::remove_file(&path);
        let _ = std::fs::remove_file(path.with_extension("state.tmp"));
    }
}

/// Delete this run's state file (and `.state.tmp`) after a clean shutdown that ended everything.
///
/// Callers: `src/main.rs` exit paths and `src/engines/office_render/worker.rs::shutdown` after
/// ending owned Office processes. A crash leaves the file for `reap_leftovers`.
pub fn remove_own_state_file() {
    remove_run_file();
}

/// Startup sweep: reap every dead run's state file in `state_folder` and end its browser tree.
///
/// ORDER: called once from `src/main.rs` before this run starts any process. For each `*.state`
/// file: `run_line` must parse with nonzero `run_created`, and `run_is_alive` must be false (live
/// runs are skipped; another session is another run). `reap` ends recorded engines; leftover records
/// are written back (`rewrite_state_file`) or the file removed when none remain;
/// `end_browsers_started_by_run` ends the dead run's browsers.
///
/// CONTRACT: a file with no readable `run` line or `run_created == 0` is left untouched (cannot be
/// vouched for; a stale file is safer than ending a foreign process).
pub fn reap_leftovers() {
    let Some(folder) = state_folder() else {
        return;
    };
    let Ok(entries) = std::fs::read_dir(&folder) else {
        return;
    };

    for entry in entries.flatten() {
        let path = entry.path();
        if path.extension().and_then(|extension| extension.to_str()) != Some("state") {
            continue;
        }

        let Ok(text) = std::fs::read_to_string(&path) else {
            continue;
        };

        let Some((run_pid, run_created)) = run_line(&text) else {
            continue;
        };
        if run_created == 0 {
            continue;
        }

        // Live run's file: another session is another run, its engines are not ours to end.
        if run_is_alive(&text) {
            continue;
        }

        let remaining = reap(&text);
        end_browsers_started_by_run(run_pid, Some(run_created));
        if remaining.is_empty() {
            let _ = std::fs::remove_file(&path);
        } else {
            rewrite_state_file(&path, run_pid, run_created, &remaining);
        }
    }
}

/// Rewrite a reaped run's file in the same wire format, keeping only the leftover records.
fn rewrite_state_file(path: &Path, run_pid: u32, run_created: u64, remaining: &[RecordedLine]) {
    let mut text = format!("run {run_pid} {run_created}\n");
    for record in remaining {
        text.push_str(&format!(
            "engine {} {} {}\n",
            record.image, record.pid, record.created
        ));
    }
    write_state_file_atomic(path, &text);
}

/// Reap one named dead run: end its recorded engines and browser tree, then drop or rewrite its file.
///
/// CONTRACT: no-op when `run_pid == 0` or the run is still alive (`is_running_match` with
/// `run_created` when nonzero, else `is_running`). No readable state file => only
/// `end_browsers_started_by_run(run_pid, run_created)`. Otherwise the file's `run` line must match
/// `run_pid` and (when `run_created` is given) `run_created`, with a nonzero file created, and the
/// run must not be alive by it, or the file is left untouched and no browser sweep runs. Caller:
/// `src/app/viewer.rs::reap_the_dead_viewer`.
pub fn reap_run(run_pid: u32, run_created: Option<u64>) {
    if run_pid == 0 {
        return;
    }

    let expected_created = run_created.filter(|&created| created != 0);
    match expected_created {
        Some(created) => {
            if is_running_match(run_pid, Some(created)) {
                return;
            }
        }
        None => {
            if is_running(run_pid) {
                return;
            }
        }
    }

    let Some(path) = run_file_for(run_pid) else {
        end_browsers_started_by_run(run_pid, expected_created);
        return;
    };

    let Ok(text) = std::fs::read_to_string(&path) else {
        end_browsers_started_by_run(run_pid, expected_created);
        return;
    };

    let Some((file_run_pid, file_created)) = run_line(&text) else {
        return;
    };
    if file_run_pid != run_pid || file_created == 0 {
        return;
    }
    if expected_created.is_some_and(|created| created != file_created) {
        return;
    }
    if is_running_match(run_pid, Some(file_created)) {
        return;
    }

    let remaining = reap(&text);
    end_browsers_started_by_run(run_pid, Some(file_created));
    if remaining.is_empty() {
        let _ = std::fs::remove_file(&path);
    } else {
        rewrite_state_file(&path, run_pid, file_created, &remaining);
    }
}

/// Whether the state file's `run` line names a live process with the same start time (not a reused
/// pid); a zero or missing start time is never taken as alive.
fn run_is_alive(text: &str) -> bool {
    let Some((pid, created)) = run_line(text) else {
        return false;
    };

    // A run whose own start time could not be read cannot be told from a process that took its id:
    // false here, and `reap_leftovers` leaves such a file alone before calling this.
    created != 0 && is_running_match(pid, Some(created))
}

/// One recorded process as a state file carries it: `engine <image> <pid> <created>`.
#[derive(Clone, Debug, PartialEq, Eq)]
struct RecordedLine {
    image: String,
    pid: u32,
    created: u64,
}

/// End the records in `text` (state-file format) and return those not confirmed gone.
///
/// CONTRACT: only `engine` lines are reaped; `run` lines are ignored. `terminate` sees all records
/// first, then `alive` is polled to one shared `PROCESS_GONE_WAIT` deadline. A record with
/// `created == 0` is never terminated (terminate closure requires created != 0) and is kept while
/// any process holds its pid (`is_running_match(pid, None)`).
fn reap(text: &str) -> Vec<RecordedLine> {
    let records: Vec<RecordedLine> = text
        .lines()
        .filter_map(engine_line)
        .map(|(image, pid, created)| RecordedLine {
            image,
            pid,
            created,
        })
        .collect();

    reap_records_with(
        records,
        |image, pid, created| created != 0 && terminate_verified(pid, image, Some(created)),
        |pid, created| is_running_match(pid, (created != 0).then_some(created)),
    )
}

/// Run `terminate` on every record, then poll `alive` to one shared `PROCESS_GONE_WAIT` deadline.
///
/// Returns the records still alive at the deadline, in input order (the ones to keep on disk).
fn reap_records_with(
    records: Vec<RecordedLine>,
    mut terminate: impl FnMut(&str, u32, u64) -> bool,
    mut alive: impl FnMut(u32, u64) -> bool,
) -> Vec<RecordedLine> {
    for record in &records {
        terminate(&record.image, record.pid, record.created);
    }

    let deadline = Instant::now() + PROCESS_GONE_WAIT;
    let mut remaining = Vec::new();
    for record in records {
        let mut still_alive = alive(record.pid, record.created);
        while still_alive && Instant::now() < deadline {
            std::thread::sleep(PROCESS_GONE_POLL);
            still_alive = alive(record.pid, record.created);
        }
        if still_alive {
            remaining.push(record);
        }
    }

    remaining
}

/// End the browser tree whose parent is `run_pid`, if that run is confirmed dead.
///
/// CONTRACT: returns when `run_pid == 0`. With nonzero `run_created`: returns when
/// `is_running_match(run_pid, Some(run_created))`. Without a start time: a live pid is treated as
/// the run itself (returns) only when its image matches this app's own
/// (`std::env::current_exe`); a different image means a reused pid and proceeds; an unreadable
/// image counts as same (returns). Ends `end_browser_tree(run_pid)`.
pub fn end_browsers_started_by_run(run_pid: u32, run_created: Option<u64>) {
    if run_pid == 0 {
        return;
    }

    if let Some(created) = run_created.filter(|&created| created != 0) {
        if is_running_match(run_pid, Some(created)) {
            return;
        }
    } else if is_running(run_pid) {
        // Without a start time: a live process running a different image than this app is a reused
        // pid, not the run whose browser tree is being ended (same image => assume the run is alive).
        let ours = std::env::current_exe()
            .ok()
            .map(|exe| exe.to_string_lossy().to_string());
        let same_image = match (image_path_of(run_pid), ours.as_deref()) {
            (Some(path), Some(ours)) => file_name(&path).eq_ignore_ascii_case(file_name(ours)),
            _ => true,
        };
        if same_image {
            return;
        }
    }

    end_browser_tree(run_pid);
}

/// End the browser tree of `run_pid`, using the start time from its state file when readable.
///
/// Caller: `src/main.rs` startup sweep over
/// `src/engines/webview_preview/environment.rs::stale_profile_pids` (runs that left a profile
/// folder but no readable state record). A live run is still skipped by
/// `end_browsers_started_by_run`.
pub fn end_browsers_started_by(run_pid: u32) {
    if run_pid == 0 {
        return;
    }

    let created = run_file_for(run_pid)
        .and_then(|path| std::fs::read_to_string(path).ok())
        .and_then(|text| run_line(&text))
        .filter(|(file_pid, created)| *file_pid == run_pid && *created != 0)
        .map(|(_, created)| created);

    end_browsers_started_by_run(run_pid, created);
}

/// End this run's own browser tree: `BROWSER_IMAGE` processes whose parent is `std::process::id()`,
/// plus descendants.
///
/// Callers: `src/engines/webview_preview/pages.rs::{shutdown,release}` and
/// `src/engines/pdf_viewer.rs::shutdown`. WHY by parent: WebView2 starts its browser as a child of
/// the requesting process, so only this process's browsers match; this catches browsers never
/// recorded (not distinguishable from an earlier engine's) that the next run's reaper would owe.
pub fn end_our_browsers() {
    end_browser_tree(std::process::id());
}

/// Browser process as `browser_tree` sees it: pid, parent pid, start time (FILETIME ticks, nonzero).
#[derive(Clone, Debug)]
struct BrowserNode {
    pid: u32,
    parent: u32,
    created: u64,
}

/// Every running `BROWSER_IMAGE` process with a readable nonzero start time.
///
/// GOTCHA: a browser whose start time cannot be read is dropped here and never ended by
/// `end_browser_tree` (verification requires the start time).
fn browser_tree() -> Vec<BrowserNode> {
    every_process()
        .into_iter()
        .filter(|(_, _, image)| {
            image
                .trim_end_matches('\0')
                .eq_ignore_ascii_case(BROWSER_IMAGE)
        })
        .filter_map(|(pid, parent, _)| {
            let created = creation_time(pid).unwrap_or(0);
            (created != 0).then_some(BrowserNode {
                pid,
                parent,
                created,
            })
        })
        .collect()
}

/// End `BROWSER_IMAGE` processes whose parent is `parent` and their descendants, deepest first.
///
/// ORDER: DFS post-order; a child is terminated before its parent (a leaf before the parent that
/// could start another). Every kill is `terminate_verified(node.pid, BROWSER_IMAGE, Some(created))`.
/// GOTCHA: root nodes match by parent pid alone; each descendant edge requires
/// `child.created >= parent.created` to reject pid reuse. Then waits up to one shared
/// `BROWSER_GONE_WAIT` deadline for every node to leave, so the profile folder is free.
fn end_browser_tree(parent: u32) {
    let nodes = browser_tree();
    let mut order: Vec<BrowserNode> = Vec::new();
    let mut visited: Vec<u32> = Vec::new();
    let mut stack: Vec<(BrowserNode, bool)> = nodes
        .iter()
        .filter(|node| node.parent == parent)
        .cloned()
        .map(|node| (node, false))
        .collect();

    while let Some((node, expanded)) = stack.pop() {
        if expanded {
            order.push(node);
            continue;
        }
        if visited.contains(&node.pid) {
            continue;
        }
        visited.push(node.pid);
        stack.push((node.clone(), true));
        for child in nodes.iter().filter(|child| {
            child.parent == node.pid
                && child.created >= node.created
                && !visited.contains(&child.pid)
        }) {
            stack.push((child.clone(), false));
        }
    }

    for node in &order {
        terminate_verified(node.pid, BROWSER_IMAGE, Some(node.created));
    }

    // A terminate is only a request: give the tree its bounded moment to leave so the profile
    // folder it held is free before the next browser starts over it.
    let deadline = Instant::now() + BROWSER_GONE_WAIT;
    for node in &order {
        let left = deadline.saturating_duration_since(Instant::now());
        if left.is_zero() {
            break;
        }
        wait_until_gone(node.pid, Some(node.created), left);
    }
}

/// Run pids parsed from the browser profile folders under `root`, excluding this run.
///
/// CONTRACT: directory entries only; the leading number of the folder name before `-` is the run
/// pid (e.g. `<pid>-pin-<instance>`); unparsable names are ignored; result sorted and deduped.
/// Caller: `src/engines/webview_preview/environment.rs::stale_profile_pids` (startup sweep in
/// `src/main.rs` -> `end_browsers_started_by`), which reaches a browser left by a version that
/// wrote no state record.
pub fn stale_run_pids(root: &Path) -> Vec<u32> {
    let ours = std::process::id();
    let Ok(entries) = std::fs::read_dir(root) else {
        return Vec::new();
    };

    let mut pids: Vec<u32> = entries
        .flatten()
        .filter(|entry| entry.path().is_dir())
        // Folder names: `<pid>` for the run's hover engine, `<pid>-pin-<instance>` for a pin's PDF
        // viewer (`src/engines/webview_preview/environment.rs::a_pins_profile_folder`); the run pid
        // is the leading number in both.
        .filter_map(|entry| {
            let name = entry.file_name().to_string_lossy().to_string();
            name.split('-').next()?.parse::<u32>().ok()
        })
        .filter(|pid| *pid != ours)
        .collect();
    pids.sort_unstable();
    pids.dedup();
    pids
}

/// Parse the `run <pid> <created>` line of a state file; `None` when absent or malformed.
fn run_line(text: &str) -> Option<(u32, u64)> {
    let line = text.lines().find(|line| line.starts_with("run "))?;
    let mut parts = line.split_whitespace();

    if parts.next()? != "run" {
        return None;
    }

    let pid = parts.next()?.parse().ok()?;
    let created = parts.next()?.parse().ok()?;

    Some((pid, created))
}

/// Parse an `engine <image> <pid> <created>` line; `None` for any other line.
fn engine_line(line: &str) -> Option<(String, u32, u64)> {
    let mut parts = line.split_whitespace();

    if parts.next()? != "engine" {
        return None;
    }

    let image = parts.next()?.to_string();
    let pid = parts.next()?.parse().ok()?;
    let created = parts.next()?.parse().ok()?;

    Some((image, pid, created))
}

// ------------------------------------------------------------- the processes

/// Terminate `pid` only after verifying its image file name and (when `Some`) its start time.
///
/// CONTRACT: `created == Some(0)` never matches (unreadable start time => never kill by name alone);
/// `created == None` skips the time check (image-only match); `Some(t)` requires
/// `creation_time_of(process) == Some(t)`. `image` is compared case-insensitively with the file name
/// of `QueryFullProcessImageNameW`. Returns `true` only when `TerminateProcess` succeeded — a
/// request, not proof of exit (see `is_running_match`, `wait_until_gone`).
pub fn terminate_verified(pid: u32, image: &str, created: Option<u64>) -> bool {
    unsafe {
        let Ok(process) = OpenProcess(
            PROCESS_TERMINATE | PROCESS_QUERY_LIMITED_INFORMATION,
            false,
            pid,
        ) else {
            // Cannot open: gone, or not ours to end; nothing to do either way.
            return false;
        };

        let named = image_path(process)
            .map(|path| file_name(&path).eq_ignore_ascii_case(image))
            .unwrap_or(false);
        let same = created
            .is_none_or(|created| created != 0 && creation_time_of(process) == Some(created));

        let ended = named && same && TerminateProcess(process, 1).is_ok();
        // Trace only: record whether the terminate took effect by the time this returned. Read as an
        // exit code (`STILL_ACTIVE`), not waited for: this path must not block, and the handle has
        // no SYNCHRONIZE right anyway. Same read as `is_running`. Unconfirmed kill = the process may
        // still hold what it held.
        let mut code = 0u32;
        let confirmed =
            ended && GetExitCodeProcess(process, &mut code).is_ok() && code != STILL_ACTIVE;
        if ended && crate::ui::preview_window::playback_trace_asked() {
            crate::ui::preview_window::note_a_playback_trace_line(&format!(
                "kill {image} pid {pid} confirmed {}",
                confirmed as u8
            ));
        }
        let _ = CloseHandle(process);

        ended
    }
}

/// Full executable path Windows reports for `pid`, or `None` when it cannot be opened/queried.
///
/// WHY the whole path and not its last element:
/// `src/ui/preview_window/audio_session.rs::the_identity_of` records it beside a session identifier
/// so the identifier's image can be checked against a real file — a name alone cannot tell two
/// builds apart, and the identifier's own copy is Windows' device spelling. Other caller:
/// `end_browsers_started_by_run` (compares image names when a run has no start time). Opens a
/// `PROCESS_QUERY_LIMITED_INFORMATION` handle on every call.
pub fn image_path_of(pid: u32) -> Option<String> {
    unsafe {
        let process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid).ok()?;
        let image = image_path(process);
        let _ = CloseHandle(process);

        image
    }
}

/// Whether any process with this pid is running (`is_running_match(pid, None)`).
///
/// CONTRACT: `ERROR_INVALID_PARAMETER` from `OpenProcess` (no such process) => `false`; any other
/// open failure (e.g. access denied) => `true`; a failed `GetExitCodeProcess` also counts as
/// running. Conservative so a live engine is not forgotten or replaced on an access refusal.
pub fn is_running(pid: u32) -> bool {
    is_running_match(pid, None)
}

/// Whether `pid` is running and, when `created` is a nonzero start time, is the same process.
///
/// CONTRACT: `created == None` or `Some(0)` skips the start-time check (pid-only match); `Some(t)`
/// with `t != 0` requires `creation_time_of(process) == Some(t)`, so a recycled pid does not match.
/// Open failure: `ERROR_INVALID_PARAMETER` => `false`; any other error => `true` (conservative, see
/// `is_running`). A failed exit-code query counts as running.
pub fn is_running_match(pid: u32, created: Option<u64>) -> bool {
    unsafe {
        match OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) {
            Ok(process) => {
                let mut code = 0u32;
                let running = GetExitCodeProcess(process, &mut code)
                    .map(|()| code == STILL_ACTIVE)
                    .unwrap_or(true);
                let same = match created {
                    Some(expected) if expected != 0 => creation_time_of(process) == Some(expected),
                    _ => true,
                };
                let _ = CloseHandle(process);

                running && same
            }
            Err(error) if error.code() == ERROR_INVALID_PARAMETER.to_hresult() => false,
            Err(_) => true,
        }
    }
}

/// Wait until `pid` (with optional `created` identity) is gone or `timeout` expires.
///
/// CONTRACT: polls `is_running_match` every `PROCESS_GONE_POLL`; returns `true` as soon as gone,
/// `false` at the deadline. Used before starting a replacement
/// (`src/engines/libreoffice_render.rs`) and by `end_browser_tree`.
pub fn wait_until_gone(pid: u32, created: Option<u64>, timeout: Duration) -> bool {
    let deadline = Instant::now() + timeout;

    loop {
        if !is_running_match(pid, created) {
            return true;
        }
        if Instant::now() >= deadline {
            return false;
        }

        std::thread::sleep(PROCESS_GONE_POLL);
    }
}

/// One process as a snapshot sees it: identity and parent facts used by ownership checks and tree walks.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ProcessFact {
    pub pid: u32,
    pub parent_pid: u32,
    pub image: String,
    /// Parent's image name from the same snapshot; `None` when the parent pid is not in the snapshot.
    pub parent_image: Option<String>,
    /// Start time in FILETIME ticks (UTC, 100 ns); 0 when it could not be read.
    pub created: u64,
}

/// Processes running `image_name` (case-insensitive), with start time and parent image from one
/// snapshot.
///
/// GOTCHA: a refused open still yields a fact with `created = 0`. Ownership treats that as not new
/// (`src/engines/office_render/engines.rs::is_new_since`), and `terminate_verified` with `Some(0)`
/// never matches, so nothing is killed by name alone.
pub fn processes_with_facts(image_name: &str) -> Vec<ProcessFact> {
    let snapshot = every_process();
    let mut facts = Vec::new();

    for (pid, parent_pid, image) in &snapshot {
        let image = image.trim_end_matches('\0');
        if !image.eq_ignore_ascii_case(image_name) {
            continue;
        }

        let parent_image = snapshot
            .iter()
            .find(|(candidate, _, _)| candidate == parent_pid)
            .map(|(_, _, parent_image)| parent_image.trim_end_matches('\0').to_string());
        facts.push(ProcessFact {
            pid: *pid,
            parent_pid: *parent_pid,
            image: image.to_string(),
            parent_image,
            created: creation_time(*pid).unwrap_or(0),
        });
    }

    facts
}

/// Start time of `pid` in FILETIME ticks; `None` when unreadable.
pub fn process_created(pid: u32) -> Option<u64> {
    creation_time(pid)
}

/// Start time of the process `handle` names, in FILETIME ticks; readable after exit while the handle
/// is held (needs `PROCESS_QUERY_LIMITED_INFORMATION`). Caller: `src/app/viewer.rs`.
pub fn creation_time_of_handle(handle: HANDLE) -> Option<u64> {
    creation_time_of(handle)
}

/// Current UTC time in FILETIME ticks (100 ns since 1601-01-01 UTC), comparable with `process_created`.
///
/// Used as an ownership cutoff in `src/engines/office_render/engines.rs`.
pub fn filetime_now() -> u64 {
    const FILETIME_UNIX_EPOCH_DIFFERENCE_SECS: u64 = 11_644_473_600;
    const TICKS_PER_SEC: u64 = 10_000_000;

    let since_unix_epoch = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default();

    FILETIME_UNIX_EPOCH_DIFFERENCE_SECS * TICKS_PER_SEC
        + since_unix_epoch.as_secs() * TICKS_PER_SEC
        + u64::from(since_unix_epoch.subsec_nanos() / 100)
}

/// Pids of processes running `image_name` (case-insensitive), from one snapshot.
///
/// Test-only in practice (`#[cfg_attr(not(test), allow(dead_code))]`).
#[cfg_attr(not(test), allow(dead_code))]
pub fn processes_named(image_name: &str) -> Vec<u32> {
    processes_with_parent(image_name)
        .into_iter()
        .map(|(pid, _)| pid)
        .collect()
}

/// Pids of processes running `image_name` whose parent pid is `parent`.
///
/// Callers: `src/engines/libreoffice_render.rs::engine_child`, `src/engines/webview_host.rs`.
pub fn processes_named_by_parent(image_name: &str, parent: u32) -> Vec<u32> {
    processes_with_parent(image_name)
        .into_iter()
        .filter(|(_, found_parent)| *found_parent == parent)
        .map(|(pid, _)| pid)
        .collect()
}

/// Pids and parent pids of every process running `image_name` (case-insensitive), from one snapshot.
fn processes_with_parent(image_name: &str) -> Vec<(u32, u32)> {
    every_process()
        .into_iter()
        .filter(|(_, _, name)| name.trim_end_matches('\0').eq_ignore_ascii_case(image_name))
        .map(|(pid, parent, _)| (pid, parent))
        .collect()
}

/// Pids of processes whose parent pid is `parent`, whatever image they run.
///
/// WHY walked from a snapshot: no record keeps a process's children (`note_player_process` stores
/// only a player pid and creation time). Callers:
/// - `src/ui/preview_window/audio_session.rs::the_children_among`: counts sessions the mixer groups
///   under a child of the player, separating "nothing started" from "not looked at".
/// - `src/ui/preview_window/custom_preview.rs::process_tree_to`: custom-preview child tree walk.
///
/// GOTCHA: raw parent links from one snapshot; a reused parent pid can appear here (creation-time
/// verification belongs to callers such as `descendants_of`).
pub fn children_of(parent: u32) -> Vec<u32> {
    every_process()
        .into_iter()
        .filter(|(_, found_parent, _)| *found_parent == parent)
        .map(|(pid, _, _)| pid)
        .collect()
}

/// Descendants of `root` (excluding `root`), deepest first, each verified to have started at or
/// after its parent.
///
/// CONTRACT: empty when `root == 0` or `root_created == 0`. Each edge requires
/// `child.created != 0 && child.created >= parent.created`: parent links outlive processes and pids
/// are reused, so a reused parent id would otherwise sweep an unrelated process.
/// ORDER: deepest first — a leaf goes before the parent that could start another.
/// Callers: `src/engines/supervisor.rs`, `src/engines/libreoffice_render.rs`.
pub fn descendants_of(root: u32, root_created: u64) -> Vec<ProcessFact> {
    if root == 0 || root_created == 0 {
        return Vec::new();
    }

    let snapshot = every_process();
    tree_below(&snapshot, root, root_created, |pid| {
        creation_time(pid).unwrap_or(0)
    })
}

/// Descendant walk over one process snapshot: BFS levels from `root`, returned deepest level first.
///
/// `created_of` supplies each candidate's start time; a child with `created == 0` or
/// `< parent_created` is rejected. `parent_image` is read from the same snapshot.
fn tree_below(
    snapshot: &[(u32, u32, String)],
    root: u32,
    root_created: u64,
    created_of: impl Fn(u32) -> u64,
) -> Vec<ProcessFact> {
    let mut levels: Vec<Vec<ProcessFact>> = Vec::new();
    let mut seen = vec![root];
    let mut frontier = vec![(root, root_created)];

    while !frontier.is_empty() {
        let mut next: Vec<(ProcessFact, u64)> = Vec::new();

        for (parent, parent_created) in &frontier {
            let parent_image = snapshot
                .iter()
                .find(|(pid, _, _)| pid == parent)
                .map(|(_, _, image)| image.trim_end_matches('\0').to_string());

            for (pid, parent_pid, image) in snapshot {
                if parent_pid != parent || seen.contains(pid) {
                    continue;
                }

                let created = created_of(*pid);
                if created == 0 || created < *parent_created {
                    continue;
                }

                seen.push(*pid);
                next.push((
                    ProcessFact {
                        pid: *pid,
                        parent_pid: *parent_pid,
                        image: image.trim_end_matches('\0').to_string(),
                        parent_image: parent_image.clone(),
                        created,
                    },
                    created,
                ));
            }
        }

        if next.is_empty() {
            break;
        }

        levels.push(next.iter().map(|(fact, _)| fact.clone()).collect());
        frontier = next
            .into_iter()
            .map(|(fact, created)| (fact.pid, created))
            .collect();
    }

    levels.into_iter().rev().flatten().collect()
}

/// Pids of every process on the machine from one `ToolHelp` snapshot; `None` when the snapshot fails.
///
/// WHY a snapshot rather than `is_running` per id: callers ask about pids a mixer's audio sessions
/// were listed under (`src/ui/preview_window/audio_session.rs`), which this app may not be able to
/// open a handle to; an access refusal must not read as "ended". A running machine always has
/// processes, so an empty snapshot means the snapshot failed => `None`, not "everything ended".
/// Callers: `src/ui/preview_window/audio_session.rs`, `src/ui/preview_window/custom_preview.rs`.
pub fn running() -> Option<Vec<u32>> {
    let running: Vec<u32> = every_process().into_iter().map(|(pid, _, _)| pid).collect();

    (!running.is_empty()).then_some(running)
}

/// Every process as `(pid, parent_pid, image)` from one `ToolHelp` snapshot; empty on snapshot failure.
///
/// GOTCHA: `szExeFile` is NUL-padded UTF-16; callers trim trailing `\0` before comparing.
fn every_process() -> Vec<(u32, u32, String)> {
    let mut found = Vec::new();

    unsafe {
        let Ok(snapshot) = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0) else {
            return found;
        };

        let mut entry = PROCESSENTRY32W {
            dwSize: std::mem::size_of::<PROCESSENTRY32W>() as u32,
            ..Default::default()
        };

        if Process32FirstW(snapshot, &mut entry).is_ok() {
            loop {
                found.push((
                    entry.th32ProcessID,
                    entry.th32ParentProcessID,
                    String::from_utf16_lossy(&entry.szExeFile),
                ));
                if Process32NextW(snapshot, &mut entry).is_err() {
                    break;
                }
            }
        }

        let _ = CloseHandle(snapshot);
    }

    found
}

/// Start time of `pid` in FILETIME ticks from `GetProcessTimes`; `None` when it cannot be opened or
/// queried.
fn creation_time(pid: u32) -> Option<u64> {
    unsafe {
        let process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid).ok()?;
        let created = creation_time_of(process);
        let _ = CloseHandle(process);

        created
    }
}

/// Start time of this process in FILETIME ticks; 0 when unreadable.
fn creation_time_self() -> u64 {
    unsafe { creation_time_of(GetCurrentProcess()).unwrap_or(0) }
}

fn creation_time_of(process: HANDLE) -> Option<u64> {
    let mut created = FILETIME::default();
    let mut exited = FILETIME::default();
    let mut kernel = FILETIME::default();
    let mut user = FILETIME::default();

    unsafe {
        GetProcessTimes(process, &mut created, &mut exited, &mut kernel, &mut user).ok()?;
    }

    Some(((created.dwHighDateTime as u64) << 32) | created.dwLowDateTime as u64)
}

/// Full image path of `process` via `QueryFullProcessImageNameW`; `None` on failure (e.g. a path
/// longer than `MAX_IMAGE_PATH`).
fn image_path(process: HANDLE) -> Option<String> {
    let mut name = [0u16; MAX_IMAGE_PATH];
    let mut length = name.len() as u32;

    unsafe {
        QueryFullProcessImageNameW(
            process,
            PROCESS_NAME_WIN32,
            windows::core::PWSTR(name.as_mut_ptr()),
            &mut length,
        )
        .ok()?;
    }

    Some(String::from_utf16_lossy(&name[..length as usize]))
}

/// Last `\`/`/`-separated element of `path`: records store image file names only, so an install in
/// another folder is still the same application.
fn file_name(path: &str) -> &str {
    path.rsplit(['\\', '/']).next().unwrap_or(path)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_the_lines_a_state_file_is_made_of() {
        let text = "run 4242 133700\nengine EXCEL.EXE 5150 133800\nengine msedgewebview2.exe 5151 133900\n";

        assert_eq!(run_line(text), Some((4242, 133700)));
        assert_eq!(
            engine_line("engine EXCEL.EXE 5150 133800"),
            Some(("EXCEL.EXE".to_string(), 5150, 133800))
        );
        assert_eq!(engine_line("run 4242 133700"), None);
        assert_eq!(run_line("engine EXCEL.EXE 5150 133800"), None);
    }

    /// A file whose `run` line lacks a nonzero start time is left alone: a stale file is safer than
    /// ending a process that is not ours.
    #[test]
    fn a_run_with_no_start_time_is_not_taken_for_a_live_one() {
        assert!(!run_is_alive("run 4242 0\n"));
        assert!(!run_is_alive("run 4242\n"));
        assert!(!run_is_alive(""));
    }

    #[test]
    fn reads_an_image_by_its_last_element() {
        assert_eq!(file_name(r"C:\Program Files\Office\EXCEL.EXE"), "EXCEL.EXE");
        assert_eq!(file_name("msedgewebview2.exe"), "msedgewebview2.exe");
        assert_eq!(file_name(""), "");
    }

    /// This process is a known-good subject for the module's own checks (`creation_time`,
    /// `is_running`, `is_running_match`, `creation_time_self`).
    #[test]
    fn knows_this_process_is_running_and_when_it_started() {
        let pid = std::process::id();
        let created = creation_time(pid).expect("a start time for this process");

        assert!(is_running(pid));
        assert!(is_running_match(pid, Some(created)));
        assert!(
            !is_running_match(pid, Some(created + 1)),
            "a different process"
        );
        assert_eq!(creation_time_self(), created);
    }

    /// `image_path_of` returns the whole path of this process's image (same file name as
    /// `current_exe`), `running` includes this pid, and pid 0 has no image.
    #[test]
    fn knows_this_processes_image_and_the_processes_still_running() {
        let pid = std::process::id();
        let image = image_path_of(pid).expect("this process's own image");

        assert_eq!(
            file_name(&image),
            file_name(
                &std::env::current_exe()
                    .expect("this process's own path")
                    .to_string_lossy()
            ),
            "the whole path of the image this process is running"
        );
        assert!(
            running().is_some_and(|running| running.contains(&pid)),
            "a snapshot of every process on the machine, this one among them"
        );
        assert_eq!(
            image_path_of(0),
            None,
            "an id no process holds has no image"
        );
    }

    /// A process not matching the recorded image, start time, or both is never terminated.
    #[test]
    fn will_not_end_a_process_that_is_not_the_one_recorded() {
        let pid = std::process::id();
        let created = creation_time(pid).expect("a start time for this process");
        let image = unsafe { image_path(GetCurrentProcess()) }
            .map(|path| file_name(&path).to_string())
            .expect("this process's own image");

        assert!(
            !terminate_verified(pid, "not-our-image.exe", Some(created)),
            "an image that does not match"
        );
        assert!(
            !terminate_verified(pid, &image, Some(created + 1)),
            "a start time that does not match, image and all"
        );
        assert!(is_running(pid), "and it is still running");
    }

    /// Spawns `ping -n 30 127.0.0.1` (a real process outliving the test's checks) as an engine
    /// stand-in; `ping.exe` is what every engine test's stand-in is.
    fn stand_in() -> std::process::Child {
        hidden_command("ping")
            .args(["-n", "30", "127.0.0.1"])
            .stdout(std::process::Stdio::null())
            .spawn()
            .expect("a stand-in process")
    }

    /// Executable file name of `pid`, as a record stores it.
    fn image_of(pid: u32) -> String {
        let process = unsafe { OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) }
            .expect("the stand-in to be openable");
        let image = image_path(process)
            .map(|path| file_name(&path).to_string())
            .expect("its image");

        unsafe {
            let _ = CloseHandle(process);
        }

        image
    }

    /// A dead run's recorded process is ended and its file removed; a live run's process and file
    /// are left alone (another session is another run).
    ///
    /// One test for both halves: one walk of one folder. Holds `STAND_IN` because it reaps real
    /// stand-in processes shared with other tests, and uses a thread-local `StateFolderOfItsOwn`.
    #[test]
    fn reaps_a_run_that_is_gone_and_leaves_a_live_one_alone() {
        let _stand_in = STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-tests")
            .join(std::process::id().to_string());
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a test folder");
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        let mut abandoned = stand_in();
        let mut held = stand_in();

        // Dead run: pid 999999999 holds the first stand-in. Live run: this process holds the second.
        std::fs::write(
            folder.join("gone.state"),
            format!(
                "run 999999999 1\nengine {} {} {}\n",
                image_of(abandoned.id()),
                abandoned.id(),
                creation_time(abandoned.id()).expect("a start time")
            ),
        )
        .expect("a written file");
        std::fs::write(
            folder.join("live.state"),
            format!(
                "run {} {}\nengine {} {} {}\n",
                std::process::id(),
                creation_time_self(),
                image_of(held.id()),
                held.id(),
                creation_time(held.id()).expect("a start time")
            ),
        )
        .expect("a written file");

        reap_leftovers();

        assert!(
            !is_running(abandoned.id()),
            "the abandoned process is ended"
        );
        assert!(is_running(held.id()), "the one a live run holds is not");
        assert!(
            !folder.join("gone.state").exists(),
            "and its file goes with it"
        );
        assert!(
            folder.join("live.state").exists(),
            "a run that is alive keeps its file"
        );

        let _ = held.kill();
        let _ = held.wait();
        let _ = abandoned.wait();
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// `record` writes `<image> <pid> <created>` into `<this pid>.state` via a `<pid>.state.tmp`
    /// rename; an identical re-record writes nothing; `forget` rewrites the file without that pid;
    /// the last forget or `remove_own_state_file` deletes it.
    ///
    /// The file's absence proves a write did not happen (equal bytes would say nothing); the test
    /// deletes it before re-recording to observe the no-op.
    #[test]
    fn state_files_are_rewritten_and_removed_as_records_come_and_go() {
        let _stand_in = STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-record-tests")
            .join(std::process::id().to_string());
        let _ = std::fs::remove_dir_all(&folder);
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        let mut engine = stand_in();
        let pid = engine.id();
        let file = folder.join(format!("{}.state", std::process::id()));

        record("ping.exe", pid);

        let written = std::fs::read_to_string(&file).expect("the record this run wrote");
        assert!(
            written.contains(&format!("engine ping.exe {pid} ")),
            "the process that was started is what is written down: {written}"
        );
        assert!(
            !folder
                .join(format!("{}.state.tmp", std::process::id()))
                .exists(),
            "the temporary file is renamed over the state file"
        );

        // Same pid, image, and start: nothing in the file would change.
        std::fs::remove_file(&file).expect("the file this run wrote");
        record("ping.exe", pid);
        assert!(!file.exists(), "a record already held is not written again");

        // A second record rewrites the file whole; forgetting the first drops only its line.
        let mut second = stand_in();
        let second_pid = second.id();
        record("ping.exe", second_pid);
        let written = std::fs::read_to_string(&file).expect("the second start wrote");
        assert!(
            written.contains(&format!("engine ping.exe {second_pid} ")),
            "the second process is written down: {written}"
        );

        forget(pid);
        assert!(record_of(pid).is_none(), "the process is no longer held");
        let written = std::fs::read_to_string(&file).expect("forget rewrote the file");
        assert!(
            !written
                .lines()
                .any(|line| line.starts_with("engine") && line.contains(&pid.to_string())),
            "the one let go of is not in the file any more: {written}"
        );
        assert!(
            written.contains(&format!("engine ping.exe {second_pid} ")),
            "and the one still held is: {written}"
        );

        // Last forget removes the run's file; `remove_own_state_file` does the same.
        forget(second_pid);
        assert!(!file.exists(), "the last forget removes the file");

        record("ping.exe", second_pid);
        assert!(file.exists(), "a record puts the file back");
        remove_own_state_file();
        assert!(!file.exists(), "a clean shutdown removes the file");

        let _ = engine.kill();
        let _ = engine.wait();
        let _ = second.kill();
        let _ = second.wait();
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// A record with `created == 0` is never killed by image name (`terminate_verified` matches none)
    /// and stays in the file while its process is alive (reaper rewrites, keeping it).
    #[test]
    fn a_record_with_no_start_time_is_not_killed_and_is_kept() {
        let _stand_in = STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-zero-created-tests")
            .join(std::process::id().to_string());
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a test folder");
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        let mut stand_in_process = stand_in();
        let pid = stand_in_process.id();
        let image = image_of(pid);
        let dead_run = 999_999_998u32;
        let file = folder.join(format!("{dead_run}.state"));
        let text = format!("run {dead_run} 1\nengine {image} {pid} 0\n");
        std::fs::write(&file, &text).expect("a written file");

        assert!(
            !terminate_verified(pid, &image, Some(0)),
            "a zero start time matches no process"
        );
        assert!(is_running(pid), "and the process is still running");

        reap_leftovers();

        assert!(is_running(pid), "the reaper does not kill it by name alone");
        assert!(file.exists(), "and keeps the unconfirmed record's file");
        let rewritten = std::fs::read_to_string(&file).expect("the rewritten state file");
        assert!(
            rewritten.contains(&format!("engine {image} {pid} 0")),
            "with the unconfirmed record still in it: {rewritten}"
        );

        let _ = stand_in_process.kill();
        let _ = stand_in_process.wait();
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// A state file with no readable `run` line, or `run_created == 0`, is left untouched by
    /// `reap_leftovers`.
    #[test]
    fn malformed_and_missing_run_files_are_left_alone() {
        let _stand_in = STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-malformed-tests")
            .join(std::process::id().to_string());
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a test folder");
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        let mut stand_in_process = stand_in();
        let pid = stand_in_process.id();
        let image = image_of(pid);
        let created = creation_time(pid).expect("a start time");
        let engine_line = format!("engine {image} {pid} {created}\n");

        let missing_run = folder.join("missing-run.state");
        let malformed = folder.join("malformed.state");
        let zero_run = folder.join("zero-run.state");
        std::fs::write(&missing_run, &engine_line).expect("a written file");
        std::fs::write(&malformed, "not a state file\n").expect("a written file");
        std::fs::write(&zero_run, format!("run 4242 0\n{engine_line}")).expect("a written file");

        reap_leftovers();

        assert!(is_running(pid), "the stand-in is not touched");
        assert!(missing_run.exists(), "a file without a run line stays");
        assert!(malformed.exists(), "a malformed file stays");
        assert!(zero_run.exists(), "a run with no start time stays");

        let _ = stand_in_process.kill();
        let _ = stand_in_process.wait();
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// `reap_records_with` keeps only records whose `alive` check reports still present at the
    /// deadline.
    #[test]
    fn the_reaper_keeps_unconfirmed_records() {
        let records = vec![
            RecordedLine {
                image: "EXCEL.EXE".to_string(),
                pid: 100,
                created: 1000,
            },
            RecordedLine {
                image: "WINWORD.EXE".to_string(),
                pid: 200,
                created: 2000,
            },
        ];

        let remaining = reap_records_with(
            records,
            |_image, _pid, _created| false,
            |pid, _created| pid == 100,
        );

        assert_eq!(
            remaining,
            vec![RecordedLine {
                image: "EXCEL.EXE".to_string(),
                pid: 100,
                created: 1000,
            }],
            "only the record whose process is still there is kept"
        );
    }

    /// `reap_run` removes the dead run's file and cleans its records; a state file whose `run` start
    /// time differs from the caller's (same pid, another run) is left untouched.
    #[test]
    fn reap_run_cleans_the_named_run_and_respects_a_reused_id() {
        let _stand_in = STAND_IN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-reap-run-tests")
            .join(std::process::id().to_string());
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a test folder");
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        let mut stand_in_process = stand_in();
        let pid = stand_in_process.id();
        let created = creation_time(pid).expect("a start time");
        let image = image_of(pid);
        let dead_run = 999_999_997u32;
        let file = folder.join(format!("{dead_run}.state"));

        // The file names the dead run, but its engine record's start time differs from the live
        // stand-in's, so the stand-in is not that record (and not alive by it).
        std::fs::write(
            &file,
            format!("run {dead_run} 1\nengine {image} {pid} {}\n", created + 1),
        )
        .expect("a written file");

        reap_run(dead_run, Some(1));

        assert!(is_running(pid), "the stand-in is not the process recorded");
        assert!(!file.exists(), "the dead run's file is removed");

        // A file whose run start time differs from `run_created`: another run's file, untouched.
        std::fs::write(&file, format!("run {dead_run} 2\n{}\n", "engine x 1 1"))
            .expect("a written file");
        reap_run(dead_run, Some(1));
        assert!(file.exists(), "another run's file is not touched");

        let _ = stand_in_process.kill();
        let _ = stand_in_process.wait();
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// `StateFolderOfItsOwn` is thread-local, so a record written from another thread cannot land
    /// in the folder this test stood in (the absence assertion in
    /// `state_files_are_rewritten_and_removed_as_records_come_and_go` would break if it could).
    ///
    /// No `STAND_IN`: the pids used (`0x7fff_ff01`, `0x7fff_ff02`) are held by no process, the shape
    /// a test build's noted player has (`src/ui/preview_window/video_playback.rs::spawn_player`).
    #[test]
    fn a_record_from_beside_a_test_does_not_reach_the_folder_it_stood_in() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-engine-record-tests")
            .join(format!("{}-guard", std::process::id()));
        let _ = std::fs::remove_dir_all(&folder);
        let _folder = StateFolderOfItsOwn::stood_at(folder.clone());

        // This thread's record lands in the folder it stood in, proving the folder is standing.
        let mine = 0x7fff_ff01;
        record("ping.exe", mine);
        let file = folder.join(format!("{}.state", std::process::id()));
        let written =
            std::fs::read_to_string(&file).expect("the file this test's own record wrote");
        assert!(
            written.contains(&format!("engine ping.exe {mine} ")),
            "the record this test made is in the folder it stood in: {written}"
        );

        // A record made on another thread does not: it goes to the test-build fallback folder,
        // because nothing thread-local is visible from another thread.
        let theirs = 0x7fff_ff02;
        std::thread::spawn(move || record("beside.exe", theirs))
            .join()
            .expect("the thread beside this one");

        let written =
            std::fs::read_to_string(&file).expect("the file this test's own record wrote");
        assert!(
            !written.contains("beside.exe"),
            "a record from beside this test does not reach the folder it stood in: {written}"
        );

        // The other thread's record was still written — to the folder every unguarded test-build
        // record goes to, `test_folder()`.
        let beside = test_folder().join(format!("{}.state", std::process::id()));
        let written =
            std::fs::read_to_string(&beside).expect("the file the record beside this test wrote");
        assert!(
            written.contains("beside.exe"),
            "the record made beside this test is written where a test's records go: {written}"
        );

        forget(mine);
        forget(theirs);
        let _ = std::fs::remove_dir_all(&folder);
    }

    /// A test build falls back to `%TEMP%\rust-hover-preview-tests-<pid>\engines`, never the
    /// machine's `%LOCALAPPDATA%\rust-hover-preview\engines` (which a real run reaps).
    ///
    /// No `STAND_IN`: reads `state_folder()` only, and no test sets `RHP_ENGINE_STATE` in the
    /// environment any more (per-test folders are thread-local, `StateFolderOfItsOwn`).
    #[test]
    fn a_tests_own_engine_state_folder_is_never_the_machines() {
        let folder = state_folder().expect("a state folder of the test's own");

        let machine = directories::BaseDirs::new()
            .expect("the machine's folders")
            .data_local_dir()
            .join("rust-hover-preview")
            .join("engines");

        assert!(
            !folder.starts_with(&machine),
            "a test's run files are in a folder of the test's own, not the machine's: {}",
            folder.display()
        );
        assert!(
            folder.starts_with(std::env::temp_dir()),
            "and it is one of the tests' own: {}",
            folder.display()
        );
    }

    /// `tree_below` drops a child older than its parent (reused parent pid, either level) and returns
    /// descendants deepest first, each with the verified `parent_image`.
    ///
    /// Synthetic snapshot: root 10 (created 100); 30 (90) is older than root and 50 (110) older than
    /// parent 40 (120), so both are rejected; the real chain 20 (110) -> 40 (120) -> 60 (130) comes
    /// back `[60, 40, 20]` with `40.parent_image == Some("child.exe")`.
    #[test]
    fn a_descendant_tree_is_verified_by_start_time_and_ordered_deepest_first() {
        let snapshot = vec![
            (10u32, 0u32, String::from("root.exe")),
            (20, 10, String::from("child.exe")),
            (30, 10, String::from("reused-parent.exe")),
            (40, 20, String::from("grandchild.exe")),
            (50, 40, String::from("older-grandchild.exe")),
            (60, 40, String::from("great-grandchild.exe")),
        ];
        let created = |pid: u32| match pid {
            10 => 100,
            20 => 110,
            30 => 90,
            40 => 120,
            50 => 110,
            60 => 130,
            _ => 0,
        };

        let found = tree_below(&snapshot, 10, 100, created);
        let pids: Vec<u32> = found.iter().map(|fact| fact.pid).collect();

        assert_eq!(
            pids,
            vec![60, 40, 20],
            "only descendants newer than their parent count, leaves before the parent that could start another"
        );
        assert_eq!(
            found
                .iter()
                .find(|fact| fact.pid == 40)
                .and_then(|fact| fact.parent_image.as_deref()),
            Some("child.exe"),
            "each fact carries the image of the parent it was verified against"
        );
    }
}
