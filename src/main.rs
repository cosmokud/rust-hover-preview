#![windows_subsystem = "windows"]

mod app;
mod cache;
mod config;
mod engines;
mod formats;
mod lang;
mod others_cache;
mod paths;
mod readers;
mod shell;
mod text;
mod ui;

use once_cell::sync::Lazy;
use std::fs;
use std::os::windows::ffi::OsStrExt;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;
use std::time::{Duration, Instant};
use windows::core::PCWSTR;
use windows::Win32::Foundation::{HANDLE, WAIT_OBJECT_0, WAIT_TIMEOUT};
use windows::Win32::Storage::FileSystem::{
    FindCloseChangeNotification, FindFirstChangeNotificationW, FindNextChangeNotification,
    FILE_NOTIFY_CHANGE_FILE_NAME, FILE_NOTIFY_CHANGE_LAST_WRITE, FILE_NOTIFY_CHANGE_SIZE,
};
use windows::Win32::System::Com::{CoInitializeEx, CoUninitialize, COINIT_APARTMENTTHREADED};
use windows::Win32::System::Threading::{ResetEvent, WaitForMultipleObjects, WaitForSingleObject};
use windows::Win32::UI::HiDpi::{
    SetProcessDpiAwareness, SetProcessDpiAwarenessContext,
    DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2, PROCESS_PER_MONITOR_DPI_AWARE,
};

/// Process exit flag: `true` while running; shutdown paths store `false` with `SeqCst`, loops poll
/// with `Acquire` or `SeqCst`. Loops that span the seam also check `app::seam::shutdown_requested()`.
pub static RUNNING: AtomicBool = AtomicBool::new(true);
/// Global configuration behind a `Mutex`. Callers generally recover poison with `into_inner`;
/// read-only budget/update helpers fall back to defaults instead.
/// `config::commit_config` mutates, saves and bumps `app::seam::config_generation` under this lock,
/// then drops it before sending `PreviewMessage::ConfigChanged` / `wake_config_watcher` / `wake_tray`.
pub static CONFIG: Lazy<Mutex<config::config::AppConfig>> =
    Lazy::new(|| Mutex::new(config::config::AppConfig::load()));

/// `RHP_STARTUP_TRACE` enables startup tracing and fixes the log path
/// (`%TEMP%/rhp-startup-trace.log`); `None` when unset.
///
/// WHY: an unset run writes nothing (same as `RHP_HOOK_TRACE` writing no probe counts in
/// `src/shell/explorer_hook/probe_trace.rs`); when set, each step appends one short line.
static STARTUP_TRACE: Lazy<Option<PathBuf>> = Lazy::new(|| {
    std::env::var_os("RHP_STARTUP_TRACE")
        .map(|_| std::env::temp_dir().join("rhp-startup-trace.log"))
});

/// Startup timings, recorded as ordered steps.
///
/// Each step line is `{step} +Nms (total Mms)` where `N` is since the previous step and `M` since
/// `new()`; the pair separates a step that is slow itself from one delayed by its predecessors.
/// The tray icon is a step of its own in `src/shell/tray/event_loop.rs::run_tray` (`tray window`,
/// `tray icon`).
///
/// Anchored once in `main` after `app::local_env::load()`, not re-read per step; the housekeeping
/// thread gets a clone so its steps share the same anchor.
#[derive(Clone)]
pub(crate) struct StartupTrace {
    started: Instant,
    last: Instant,
}

impl StartupTrace {
    /// Start a trace anchored at `Instant::now()`; truncates the log file when tracing is enabled.
    pub(crate) fn new() -> Self {
        // Log holds this run's steps only: a later reading must see one start, not every run's.
        if let Some(path) = &*STARTUP_TRACE {
            let _ = fs::write(path, b"");
        }

        let now = Instant::now();
        Self {
            started: now,
            last: now,
        }
    }

    /// Record `step`: no-op unless `RHP_STARTUP_TRACE` is set; only then is `last` advanced and a
    /// line appended.
    pub(crate) fn step(&mut self, step: &str) {
        let Some(path) = &*STARTUP_TRACE else {
            return;
        };

        let now = Instant::now();
        let line = format!(
            "{step} +{}ms (total {}ms)\n",
            now.duration_since(self.last).as_millis(),
            now.duration_since(self.started).as_millis(),
        );
        self.last = now;
        write_startup_step(path, &line);
    }
}

/// Best-effort append of one trace line: open with create+append, ignore open/write errors.
/// WHY: a trace failure must never fail startup.
fn write_startup_step(path: &Path, line: &str) {
    use std::io::Write;

    if let Ok(mut file) = fs::OpenOptions::new().create(true).append(true).open(path) {
        let _ = file.write_all(line.as_bytes());
    }
}

fn main() {
    app::local_env::load();

    // Anchor first (right after `.env.local` load) so every measured step shares one start
    // (`StartupTrace`).
    let mut trace = StartupTrace::new();

    // Decide the run role before any side effect (`src/app/detach.rs::Startup`): `Refused` (bad
    // switch) returns; `Elevated` performs the startup-task write and exits; `Viewer(tray_pid)`
    // becomes a render-only viewer; only `Tray` claims the single-instance mutex, reaps leftovers and
    // creates the tray icon below.
    match app::detach::startup_mode() {
        app::detach::Startup::Tray => {}
        app::detach::Startup::Refused => return,
        // Elevated helper: performs the one write an unelevated process cannot make (logon scheduled
        // task and compatibility-elevation mark via `app::startup::apply_for_the_helper`), then exits.
        // Re-launched as the same exe with `app::startup::ELEVATE_SWITCH` through Shell `runas`, so
        // there is one binary to ship/sign/test.
        app::detach::Startup::Elevated(apply) => {
            app::startup::apply_for_the_helper(apply);
            return;
        }
        app::detach::Startup::Viewer(tray) => {
            run_a_viewer(&mut trace, tray);
            return;
        }
    }

    // A second instance exits here before any hook/window/thread is created. The guard lives in
    // `src/app/single_instance.rs::HELD`, not this frame, so a tray handing over to a successor can
    // release the mutex first (`single_instance::let_go_early`).
    if !app::single_instance::acquire() {
        return;
    }
    trace.step("instance guard");

    // Publish run facts in a named section before any publishing thread starts, so no thread sees the
    // facts move under it (`src/app/seam.rs::the_facts`). `false` when the section cannot be opened:
    // this run then has nothing cross-process to share and draws its own previews below.
    let the_seam_is_open = app::seam::open_the_seam_section();
    trace.step("seam section");

    configure_dpi_awareness();
    trace.step("dpi awareness");

    // Load UI text once: baked languages plus the `lang` folder snapshot (file edits apply at next
    // start), resolving `config.ini`'s `language` against Windows' UI locale
    // (`src/lang/mod.rs::boot`). Must run before the tray builds its first menu labels.
    lang::boot();
    trace.step("language");

    sync_startup_setting(&mut trace);
    trace.step("startup setting");

    // End recorded engine/player processes and browser trees of dead runs before this run can
    // start any (`src/app/engine_processes.rs::reap_leftovers`). Live runs' records are skipped:
    // another session's engines are its own.
    app::engine_processes::reap_leftovers();
    trace.step("engine leftovers");

    // Browsers of runs that left no state record: `stale_profile_pids` maps folders under
    // `src/engines/webview_preview/environment.rs::profile_root` (`<pid>` or `<pid>-pin-<instance>`)
    // to run pids; `end_browsers_started_by` ends that parent's browser children only when the run
    // is not confirmed live (`engine_processes::end_browsers_started_by_run`).
    for pid in engines::webview_preview::stale_profile_pids() {
        app::engine_processes::end_browsers_started_by(pid);
    }
    trace.step("browser sweep");

    // STA COM for the main thread; HRESULT ignored, paired with `CoUninitialize` at exit.
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }
    trace.step("com");

    // Decide where previews are drawn, once per run (`src/app/viewer.rs`):
    // - true: seam section is open and `viewer::begin_the_viewer()` got a readiness answer; messages
    //   cross the seam rings and the viewer process owns preview loop/media/engines.
    // - false: fallback single-process road; this process spawns `run_preview_window` and uses its
    //   own channel. No switching back and no second viewer attempt after giving up;
    //   `viewer::note_the_road` traces the choice under `RHP_SEAM_TRACE`.
    let two_processes = the_seam_is_open && app::viewer::begin_the_viewer();
    app::viewer::note_the_road(two_processes);
    let mut preview_handle = None;
    if two_processes {
        app::seam::carry_messages_in_the_rings();
    } else {
        // Fallback road: single process with its own preview thread and channel, as before the viewer
        // split.
        preview_handle = Some(std::thread::spawn(|| {
            ui::preview_window::run_preview_window();
        }));
    }

    // Startup housekeeping (files only, no process reaping) runs on its own thread so deleting
    // leftovers from earlier runs does not delay the tray icon: `document_cache::discard_leftovers`
    // removes loose temp-folder files and leftover engine stage folders;
    // `webview_preview::clear_stale_profiles` removes stale browser profile folders (dead or unowned
    // pids).
    //
    // ORDER: started after `begin_the_viewer` so that, if the newly begun viewer has already made a
    // profile folder, its pid is live when `clear_stale_profiles` reads the folder list and the
    // sweep skips it (`src/engines/webview_preview/environment.rs::clear_stale_profiles_in`).
    //
    // The two sweeps above stay on the main thread: they end processes that must not sit beside a new
    // engine started by the first hover. Housekeeping can instead race the first hover's temp-folder
    // writes (scratch files); `src/engines/document_cache.rs::page` stats a page before handing it
    // back and drops missing entries, so a swept page is rendered again, never served while missing.
    let mut housekeeping = trace.clone();
    std::thread::spawn(move || {
        // Removes loose files directly under `document_cache::temp_folder()` (not the `document`/
        // `image` page subfolders) plus leftover engine stage folders; kept pages stay so a document
        // rendered before this run is read, not rendered again.
        engines::document_cache::discard_leftovers();

        // Removes browser profile folders of dead or unowned runs under
        // `webview_preview::environment::profile_root`; folders whose pid is live (this tray, the
        // viewer just begun) and this run's own folders are skipped.
        engines::webview_preview::clear_stale_profiles();

        housekeeping.step("housekeeping");
    });
    trace.step("housekeeping started");

    // Config watcher thread: tray detects and publishes manual edits, viewers follow generation
    // bumps (`watch_the_configuration`).
    let config_watch_handle = std::thread::spawn(watch_the_configuration);

    // Explorer hook thread: senses the hovered file and publishes hovers/picks
    // (`src/shell/explorer_hook/main_loop.rs::run_explorer_hook`).
    let hook_handle = std::thread::spawn(|| {
        shell::explorer_hook::run_explorer_hook();
    });

    // Tray's own low-level mouse hook only in fallback mode. With a viewer, the viewer's
    // `shell::wheel_input::spawn_wheel_watcher` owns the hook because every notch action (pin
    // zoom/volume, model band, text scroll/zoom) is rendered in the viewer process, and `WH_MOUSE_LL`
    // callbacks run in the process that installed the hook. In fallback mode the same hook also
    // counts wheel ticks so an Explorer scroll under a parked pointer re-resolves the hovered item.
    let mut wheel_handle = None;
    if !two_processes {
        wheel_handle = Some(shell::wheel_input::spawn_wheel_watcher());
    }

    // Bind pin/toggle/trigger chords before starting the low-level keyboard hook so the first press
    // uses the configured bindings. The hook counts the pin key into every viewer block and handles
    // the preview shortcut and pin navigation keys (`shell::key_input`).
    shell::key_input::refresh();
    let key_handle = shell::key_input::spawn_key_watcher();
    trace.step("threads");

    // Request a startup update check (`app::updates::request_check`): skipped when
    // `AppConfig::check_for_updates` is off (`System → Check for Updates`); otherwise spawns a thread
    // so startup never waits on the network. The tray timer (`TIMER_CHECK`) and each menu opening
    // request later checks, all rate-limited by `update_check_hours`. A check that finds an update
    // with `silent_auto_update` installs only when `app::updates::the_app_is_idle()`, else marks the
    // install owed for the tray's `TIMER_DUE` tick (`AWAITING_INSTALL`).
    app::updates::request_check();
    trace.step("update check");

    // Tray message loop blocks until exit; notes the `tray window` and `tray icon` trace steps
    // (`src/shell/tray/event_loop.rs::run_tray`).
    shell::tray::run_tray(&mut trace);

    // ORDER: clear RUNNING, wake every blocked loop (preview, config watcher, hook pumps), then
    // join/tear down threads and engines below.
    RUNNING.store(false, Ordering::SeqCst);
    app::seam::wake_preview_loop();
    app::seam::wake_config_watcher();
    shell::wheel_input::request_stop();
    shell::key_input::request_stop();

    // Ask serving + detached viewers to tear down engines/resident (`seam::request_shutdown`), then
    // wait up to 500 ms for their seam blocks' owners to exit; any straggler is still killed by the
    // global job's `KILL_ON_JOB_CLOSE` when this process ends (`src/app/engine_processes.rs`).
    if two_processes {
        app::seam::request_shutdown();
        let deadline = Instant::now() + Duration::from_millis(500);
        let self_pid = std::process::id();
        while Instant::now() < deadline && app::seam::any_live_viewer_other_than(self_pid) {
            std::thread::sleep(Duration::from_millis(10));
        }
    }

    // ORDER: fallback preview thread joined before engines shut down; it owns the engines in this
    // mode and may be inside a call on one.
    if let Some(preview_handle) = preview_handle {
        let _ = preview_handle.join();
    }

    // Joins the Office worker only when idle; a COM call into Office cannot be cancelled, so a stuck
    // worker is detached and its own Office processes are ended
    // (`src/engines/office_render/worker.rs::shutdown`).
    engines::office_render::shutdown();

    // Ends this app's WebView2 browser tree (never a user's browser) and removes this run's profile
    // folder (`src/engines/webview_preview/pages.rs::shutdown`).
    engines::webview_preview::shutdown();

    // Ends a pin's PDF viewer browser tree and removes its profile folders
    // (`src/engines/pdf_viewer.rs::shutdown`).
    engines::pdf_viewer::shutdown();

    // mpv stays resident between hovers; ending the run lets it go
    // (`src/ui/preview_window/mpv_resident.rs::shut_down_the_resident`).
    ui::preview_window::shut_down_the_resident();

    // Clean run released everything it started; remove this run's state file
    // (`src/app/engine_processes.rs::remove_own_state_file`).
    app::engine_processes::remove_own_state_file();

    // `hook_handle` is dropped, not joined: every probe crosses into Explorer and a hung shell can
    // hold that crossing indefinitely (same reason the Office worker is not joined when busy); the
    // hook thread dies with the process.
    drop(hook_handle);
    if let Some(wheel_handle) = wheel_handle {
        let _ = wheel_handle.join();
    }
    let _ = key_handle.join();
    let _ = config_watch_handle.join();

    // ORDER: paired with the `CoInitializeEx(COINIT_APARTMENTTHREADED)` call above, after thread
    // joins.
    unsafe {
        CoUninitialize();
    }
}

fn configure_dpi_awareness() {
    unsafe {
        // Prefer PER_MONITOR_AWARE_V2 (correct per-monitor scaling for layered windows); fall back
        // to legacy PROCESS_PER_MONITOR_DPI_AWARE if v2 is unavailable. Errors ignored.
        if SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2).is_err() {
            let _ = SetProcessDpiAwareness(PROCESS_PER_MONITOR_DPI_AWARE);
        }
    }
}

fn sync_startup_setting(trace: &mut StartupTrace) {
    // `run_at_startup` in config.ini is an instruction: `honour_the_configuration` repairs a removed
    // or disabled entry and writes the machine's real state back into config.ini, so the tray row
    // and config.ini never disagree. Also asked on every tray menu opening (a few registry reads);
    // see `src/app/startup.rs::honour_the_configuration`.
    if app::startup::honour_the_configuration() {
        trace.step("startup entry written");
    }

    // Repair an existing startup entry that names another copy (portable copy, older install, moved
    // folder): only touches an entry already present — never creates one when absent — by rewriting/
    // re-enabling it to this copy when no task is present; it removes the entry only when
    // `elevated_start_wanted()` routes `enable_startup` to `enable_the_task`, which deletes the
    // `Run` value and registers the task. Whether the app starts at all is
    // `honour_the_configuration`'s answer above (`src/app/startup.rs::repair_startup_entry`).
    if app::startup::repair_startup_entry() {
        trace.step("startup entry repaired");
    }
}

/// Render-only process for run `tray`: preview loop, low-level wheel hook, no Explorer hook, keyboard
/// hook, tray icon or startup sweeps.
///
/// Every preview of the run is drawn here: layered window, pins, players, engines, pages. Spawned by
/// the tray with `--viewer <tray_pid>` (`src/app/detach.rs::parse`); the tray pid names the seam
/// section this process joins (rather than creates) and the channel events messages cross
/// (`src/app/seam.rs::the_seam_name`).
fn run_a_viewer(trace: &mut StartupTrace, tray: u32) {
    // Join the tray's seam section; on failure return here (no section -> nothing to read or message;
    // the tray begins another viewer on the next show: `src/app/viewer.rs::make_sure_a_viewer_is_standing`).
    if !app::seam::join_the_seam_section(tray) {
        return;
    }
    // Make the seam rings the message road in both directions for this viewer
    // (`seam::carry_messages_in_the_rings`); no per-process channel for cross-process messages.
    app::seam::carry_messages_in_the_rings();
    // Create this viewer's own wake event before any hook/thread can be woken by name
    // (`seam::note_the_viewers_wake_event`; the tray opens it in `seam::wake_the_viewer_of`).
    app::seam::note_the_viewers_wake_event();
    trace.step("seam section");

    configure_dpi_awareness();
    trace.step("dpi awareness");

    // Viewer boots its own language snapshot (`lang::boot`): a detached window's pin menus, caption
    // and cards render from the same baked + folder files resolved against the same setting; no
    // runtime watching of language files.
    lang::boot();
    trace.step("language");

    // STA COM on the viewer main thread; HRESULT ignored, paired with `CoUninitialize` at the end.
    // GOTCHA: the preview loop runs on the spawned thread, which initializes its own apartments for
    // Windows.Data.Pdf and WIC at the top of `run_preview_window`
    // (`pdf_preview::initialize_apartment` / `wic_image::initialize_apartment`); page layout does not
    // run on this thread.
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }
    trace.step("com");

    let preview_handle = std::thread::spawn(|| {
        let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(
            ui::preview_window::run_preview_window,
        ));
        // The preview loop is the viewer: if `run_preview_window` panics or returns while the process
        // is not shutting down, this process would stay alive with nothing drawing while the tray
        // still judges it alive by its process handle. Release the seam block so `seam::owner_is_alive`
        // stops treating the owner as live, then exit 101 (panic-style) so the tray spawns a
        // replacement on the next show (`src/app/viewer.rs`) and reaps this run's engines/browsers/
        // profile when it replaces the handle.
        if outcome.is_err() || (RUNNING.load(Ordering::Acquire) && !app::seam::shutdown_requested())
        {
            app::seam::release_this_block();
            std::process::exit(101);
        }
    });

    // Viewer config watcher: `watch_the_configuration` sees `Startup::Viewer`, so `owns_manual_edits`
    // is false (no folder watch, no manual-edit publish). It waits on the tray's config event; a
    // generation change wakes the preview loop, which reloads its own CONFIG copy and applies the
    // diff (`reload_config_for_event_loop` on generation change or `PreviewMessage::ConfigChanged`).
    // A detached window depends on this path because it no longer reads the tray's rings.
    let config_watch_handle = std::thread::spawn(watch_the_configuration);

    // The one input hook a viewer installs: the low-level mouse hook
    // (`shell::wheel_input::spawn_wheel_watcher`). A pin is `WS_EX_NOACTIVATE` / unfocused, so Windows
    // delivers its wheel notches to Explorer unless this hook claims them; `WH_MOUSE_LL` callbacks run
    // in the installing process, so the viewer (where zoom/volume/scroll/band actions render) installs
    // its own. The Explorer hook and the keyboard hook stay tray-only.
    //
    // Pin key chords are a per-process atomic table the hooks read; `key_input::refresh()` binds
    // `PIN_CHORDS` here for this viewer. The mouse half (`mouse3` by default) never reaches a keyboard
    // hook, so the mouse hook counts it here via `key_input::note_mouse_button`; without this
    // `refresh()` the viewer's mouse hook would match no chord and count nothing. The keyboard half
    // still works because the tray's keyboard hook was refreshed at tray start and counts into every
    // viewer block (`seam::note_a_pin_press_at`).
    shell::key_input::refresh();
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!(
            "seam: the viewer's pin key is bound {}",
            shell::key_input::pin_key_is_bound() as u8
        );
    }
    let wheel_handle = shell::wheel_input::spawn_wheel_watcher();
    trace.step("threads");

    // End this viewer when the tray exits: always installed, because the tray job's
    // `KILL_ON_JOB_CLOSE` is best-effort (`src/app/engine_processes.rs::adopt` can refuse a viewer
    // already in a non-nestable job) — when adoption fails the job kill never happens and this
    // watcher is the only exit path. Watches the tray process handle and triggers the graceful stop
    // (`RUNNING` false + viewer-exit wake) via `app::detach::watch_the_process`.
    app::detach::watch_the_process(tray);

    while RUNNING.load(Ordering::Acquire) && !app::seam::shutdown_requested() {
        app::seam::wait_for_the_viewer_exit();
    }
    RUNNING.store(false, Ordering::SeqCst);
    app::seam::wake_preview_loop();
    app::seam::wake_config_watcher();

    shell::wheel_input::request_stop();

    // ORDER: preview thread joined before engines shut down; it owns them and may be inside a call
    // on one.
    let _ = preview_handle.join();

    // Viewer owns its engine processes too (`office_render`, `webview_preview`, `pdf_viewer`, mpv
    // resident); end them with the viewer so nothing outlives its window.
    engines::office_render::shutdown();
    engines::webview_preview::shutdown();
    engines::pdf_viewer::shutdown();
    ui::preview_window::shut_down_the_resident();

    // Clean run released everything it started; remove this run's state file
    // (`src/app/engine_processes.rs::remove_own_state_file`).
    app::engine_processes::remove_own_state_file();

    let _ = wheel_handle.join();
    let _ = config_watch_handle.join();

    // All publishing threads have stopped; reset this seam block and clear its owner so the next
    // viewer can claim it and `seam::owner_is_alive` sees it as gone (`seam::release_this_block`).
    app::seam::release_this_block();

    unsafe {
        CoUninitialize();
    }
}

/// Watch `config.ini` / `app::seam::config_changed_event` off the hot path.
///
/// Only the tray (`Startup::Tray`, `owns_manual_edits`) detects and publishes manual edits: it
/// watches `config_path.parent()` with `FindFirstChangeNotificationW` beside the config-changed
/// event and compares file mtime. A hand edit reloads under the `CONFIG` lock, bumps
/// `seam::config_generation`, then sends `PreviewMessage::ConfigChanged` and wakes tray/viewers.
/// Viewers have no folder watch: they wait on the config event; a generation bump wakes their
/// preview loop, which reloads its own CONFIG copy and applies the diff
/// (`reload_config_for_event_loop`).
///
/// WHY tray-only: if a viewer noticed an edit first and bumped generation before the tray read the
/// file, the tray's next turn could see the new generation, refresh its mtime and never reload.
///
/// Wait paths: tray with folder watch waits on event + folder (infinite when both exist; 1000 ms
/// timeout when only one exists); tray without folder watch waits on the event for
/// `FALLBACK_POLL_MS` (1000 ms); viewer waits on the event with no timeout, or sleeps 1000 ms if
/// the event handle is unavailable. Shutdown sets the flags and signals the event; waits without an
/// event are bounded by `FALLBACK_POLL_MS`. `FolderChangeWatch::drop` closes the folder handle.
fn watch_the_configuration() {
    const FALLBACK_POLL_MS: u64 = 1000;
    let config_path = config::config::AppConfig::config_path();
    let mut last_modified = config_modified(&config_path);
    let mut last_gen = app::seam::config_generation();
    let owns_manual_edits = matches!(app::detach::startup_mode(), app::detach::Startup::Tray);
    let mut folder_watch = if owns_manual_edits {
        watch_config_folder(config_path.as_deref())
    } else {
        None
    };
    let event = app::seam::config_changed_event();
    let event_available = !event.0.is_null();

    loop {
        if !RUNNING.load(Ordering::Acquire) || app::seam::shutdown_requested() {
            break;
        }

        // Settle any generation bump before sleeping again: refresh mtime, wake preview loop; tray
        // also rebinds key_input (which reads the new CONFIG under its lock).
        let current_gen = app::seam::config_generation();
        if current_gen != last_gen {
            last_gen = current_gen;
            last_modified = config_modified(&config_path);
            app::seam::wake_preview_loop();
            if owns_manual_edits {
                shell::key_input::refresh();
            }
            continue;
        }

        let folder = folder_watch.as_ref().map(|watch| watch.0);
        let fallback_poll = owns_manual_edits && folder.is_none();
        let waited = match (event_available, folder) {
            (true, Some(folder)) => unsafe {
                WaitForMultipleObjects(&[event, folder], false, u32::MAX)
            },
            (true, None) if fallback_poll => unsafe {
                WaitForSingleObject(event, FALLBACK_POLL_MS as u32)
            },
            (true, None) => unsafe { WaitForSingleObject(event, u32::MAX) },
            (false, Some(folder)) => unsafe {
                WaitForSingleObject(folder, FALLBACK_POLL_MS as u32)
            },
            (false, None) => {
                std::thread::sleep(Duration::from_millis(FALLBACK_POLL_MS));
                WAIT_TIMEOUT
            }
        };
        if !RUNNING.load(Ordering::Acquire) || app::seam::shutdown_requested() {
            break;
        }

        if event_available && waited == WAIT_OBJECT_0 {
            let _ = unsafe { ResetEvent(event) };
        }
        let timed_out = waited == WAIT_TIMEOUT;
        let folder_signaled = match folder {
            Some(handle) if !fallback_poll => unsafe {
                WaitForSingleObject(handle, 0) == WAIT_OBJECT_0
            },
            Some(_) => timed_out,
            None => false,
        };
        if folder_signaled {
            let rearmed = folder_watch
                .as_ref()
                .is_some_and(|watch| unsafe { FindNextChangeNotification(watch.0) }.is_ok());
            if !rearmed {
                // Drop a watch that cannot be re-armed rather than leave a handle that signals every
                // wait; the bounded timeout path takes over.
                folder_watch = None;
            }
        }

        // A generation change since the wait (e.g. from the tray's own publish) is settled at the
        // top of the loop before treating a timestamp change as a hand edit.
        if app::seam::config_generation() != last_gen {
            continue;
        }
        if !owns_manual_edits || !(folder_signaled || (fallback_poll && timed_out)) {
            continue;
        }

        let modified = config_modified(&config_path);
        if modified == last_modified {
            continue;
        }

        let mut config = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
        // Re-check under the CONFIG lock: if a publication bumped generation after the check above,
        // this mtime came from that save/publish, not a hand edit; let the top of the loop settle it.
        if app::seam::config_generation() != last_gen {
            drop(config);
            continue;
        }
        last_modified = modified;

        let changed = config.reload_from_disk_keeping_our_own_levels();
        // Manual edit: reload via `reload_from_disk_keeping_our_own_levels` (keeps volume levels
        // this process wrote); bump generation under the CONFIG lock, then notify.
        last_gen = app::seam::bump_config_generation();
        drop(config);
        app::seam::send_preview(app::seam::PreviewMessage::ConfigChanged);
        app::seam::wake_config_watcher();
        app::seam::wake_tray();

        // Drop CONFIG before follow-up work: `key_input::refresh()` below locks CONFIG again, and
        // publishing can wake a preview loop that reloads it under its own lock.
        if changed.0 {
            ui::preview_window::publish_tray_volume(false);
        }
        if changed.1 {
            ui::preview_window::publish_tray_volume(true);
        }

        shell::key_input::refresh();
    }
}

/// `config.ini` mtime as the watcher compares it; `None` if the path is missing or unreadable.
fn config_modified(path: &Option<PathBuf>) -> Option<std::time::SystemTime> {
    path.as_ref()
        .and_then(|path| fs::metadata(path).ok())
        .and_then(|meta| meta.modified().ok())
}

/// Folder change-notification handle; `drop` calls `FindCloseChangeNotification`.
struct FolderChangeWatch(HANDLE);

impl Drop for FolderChangeWatch {
    fn drop(&mut self) {
        let _ = unsafe { FindCloseChangeNotification(self.0) };
    }
}

/// Start a non-recursive `FindFirstChangeNotificationW` watch on `config.ini`'s parent filtered to
/// last-write, file-name and size changes; `None` if there is no parent or the call fails.
fn watch_config_folder(config_path: Option<&Path>) -> Option<FolderChangeWatch> {
    let folder = config_path?.parent()?;
    let folder: Vec<u16> = folder
        .as_os_str()
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();
    match unsafe {
        FindFirstChangeNotificationW(
            PCWSTR(folder.as_ptr()),
            false,
            FILE_NOTIFY_CHANGE_LAST_WRITE | FILE_NOTIFY_CHANGE_FILE_NAME | FILE_NOTIFY_CHANGE_SIZE,
        )
    } {
        Ok(handle) => Some(FolderChangeWatch(handle)),
        Err(_) => None,
    }
}
