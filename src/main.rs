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

// Global state
pub static RUNNING: AtomicBool = AtomicBool::new(true);
pub static CONFIG: Lazy<Mutex<config::config::AppConfig>> =
    Lazy::new(|| Mutex::new(config::config::AppConfig::load()));

/// Whether `RHP_STARTUP_TRACE` asks for what the start cost to be written out, and where.
///
/// A run without the variable set writes nothing anywhere, the way `RHP_HOOK_TRACE` writes no
/// probe counts: what the steps below are for is a start that is being measured, and where a
/// launch is spent is otherwise only reasoned about. The file is a handful of tiny appends,
/// written once per step and only by the run that asked for them.
static STARTUP_TRACE: Lazy<Option<PathBuf>> = Lazy::new(|| {
    std::env::var_os("RHP_STARTUP_TRACE")
        .map(|_| std::env::temp_dir().join("rhp-startup-trace.log"))
});

/// The start, as the steps it is made of.
///
/// Each step is noted with what it took and what the process has taken by then, and the two
/// are read together: a step that is slow by itself and a step that is only slow because
/// everything in front of it was are told apart by the pair, and the total is the number the
/// user feels — the moment the tray icon is there is a step of its own (see
/// `shell::tray::run_tray`).
///
/// It is carried from `main` rather than read from a clock of its own, so that what is
/// measured is the process's own start rather than the moment the first step happened to be
/// noticed. The housekeeping thread carries a copy, which is what gives that thread's steps
/// the same anchor as the ones on this path.
#[derive(Clone)]
pub(crate) struct StartupTrace {
    started: Instant,
    last: Instant,
}

impl StartupTrace {
    /// The trace to note a start against, taken as the first thing `main` does.
    pub(crate) fn new() -> Self {
        // The file holds this run's steps rather than every run's: what is read afterwards is
        // one start, and a file that was never cleared would make the second reading of one a
        // walk through the first.
        if let Some(path) = &*STARTUP_TRACE {
            let _ = fs::write(path, b"");
        }

        let now = Instant::now();
        Self {
            started: now,
            last: now,
        }
    }

    /// Note that the start has reached `step`.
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

/// Append one line to the trace file, or nothing at all when it cannot be opened — a trace is
/// something a run is asked for, and a run whose trace cannot be written is a run that has
/// nothing to say about the machine's drive rather than a start that must fail.
fn write_startup_step(path: &Path, line: &str) {
    use std::io::Write;

    if let Ok(mut file) = fs::OpenOptions::new().create(true).append(true).open(path) {
        let _ = file.write_all(line.as_bytes());
    }
}

fn main() {
    app::local_env::load();

    // Taken first, so that what the steps below are measured from is the process's own start
    // rather than the first moment anything looked at the clock (see `StartupTrace`).
    let mut trace = StartupTrace::new();

    // **Which of the two runs this is, before anything is claimed or swept.** A detached window is
    // a process of this same executable begun by the tray app's own hand (see `app::detach`), and
    // the three things a second process must not do are all below: claim the single-instance mutex,
    // reap what earlier runs left behind, and put an icon in the tray.
    match app::detach::startup_mode() {
        app::detach::Startup::Tray => {}
        app::detach::Startup::Refused => return,
        // The elevated copy of this app that makes the one write an unelevated run may not make:
        // registering or removing the scheduled task that starts this app at a logon with
        // administrator rights. It writes one thing and exits — no tray, no viewer, no instance —
        // and it is here rather than in a helper executable because it is this same program with a
        // token Windows raised, which is one path to ship, sign and test rather than two.
        app::detach::Startup::Elevated(apply) => {
            app::startup::apply_for_the_helper(apply);
            return;
        }
        app::detach::Startup::Viewer(tray) => {
            run_a_viewer(&mut trace, tray);
            return;
        }
    }

    // Bail out before any hook, window, or thread is created when the app is
    // already running, so only the first instance stays in the tray.
    // A launch that is a second instance ends here, before any hook, window or thread of it is made.
    // The claim itself is kept by the module rather than by this frame, so that a tray ending itself
    // for a copy of itself can hand the name over before that copy looks for it (see
    // `single_instance::let_go_early`).
    if !app::single_instance::acquire() {
        return;
    }
    trace.step("instance guard");

    // The facts this run publishes are a section of its own from here on (see `app::seam::the_facts`),
    // opened before the threads that publish are begun so that no thread starts on this process's own
    // copy and finds the facts moved under it. A run that could not open one has nothing a second
    // process could read, and draws its own previews below.
    let the_seam_is_open = app::seam::open_the_seam_section();
    trace.step("seam section");

    configure_dpi_awareness();
    trace.step("dpi awareness");

    // The app's words: the languages this build carries and the ones the `lang` folder holds,
    // read once here — an edit to a file in the folder is answered at the next start — with the
    // `language` setting resolved against what Windows itself speaks. Before the tray exists,
    // since the tray's first menu is already words.
    lang::boot();
    trace.step("language");

    sync_startup_setting(&mut trace);
    trace.step("startup setting");

    // The Office engines and browsers earlier runs started are ended here, before
    // this run can start one of its own: a run that was killed, or crashed, never
    // ends what it started, and a leftover engine is both a process nobody is using
    // and the thing a new engine would be a duplicate of. Only what a run that is
    // gone was holding is ended — a run that is still alive is another session, and
    // its engines are its own.
    app::engine_processes::reap_leftovers();
    trace.step("engine leftovers");

    // And the browsers of the runs that left no record: every profile folder under
    // the engine's own folder is named for the run that made it, so a folder whose
    // browser is still holding it names a browser to end. What the record above
    // catches for the runs that wrote one, this catches for the versions of this app
    // that did not.
    for pid in engines::webview_preview::stale_profile_pids() {
        app::engine_processes::end_browsers_started_by(pid);
    }
    trace.step("browser sweep");

    // Initialize COM
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }
    trace.step("com");

    // **Where a preview is drawn, which is the one thing this run decides about itself.** A viewer of its
    // own where one could be begun — the frame of every preview from here on, in a process that opens the
    // file on its own thread and owns the media it opened — and this process where it could not, which is
    // exactly the run this app was before the split: one process, its own channel, its own preview thread.
    // The road is taken once and never again: there is no switching back, and no second attempt at a viewer
    // a run has given up on (see `app::viewer`).
    let two_processes = the_seam_is_open && app::viewer::begin_the_viewer();
    app::viewer::note_the_road(two_processes);
    let mut preview_handle = None;
    if two_processes {
        app::seam::carry_messages_in_the_rings();
    } else {
        // The fallback road: this process renders, which is exactly the run this app was before the
        // split (see `app::viewer`).
        preview_handle = Some(std::thread::spawn(|| {
            ui::preview_window::run_preview_window();
        }));
    }

    // Everything that is left is files rather than processes, and none of it is anything the
    // app has to be able to preview with: what a render that was ended mid-flight left in the
    // temp folder, and the browser profiles of the runs that are gone. What that costs grows
    // with what those runs left behind — thousands of files is a few thousand deletions — and
    // what the user is waiting for is a tray icon, which is a window and an icon and nothing
    // else, so it is done on a thread of its own rather than between the launch and the icon.
    //
    // **Started after `begin_the_viewer`** so a viewer this run has just begun is alive before the
    // sweep looks for profiles to clear: `clear_stale_profiles` leaves every profile whose live
    // pid owns it alone (see `webview_preview::clear_stale_profiles`), and starting the sweep
    // second means the viewer's own folder is already named by a live pid when it is read.
    //
    // The two sweeps above are deliberately not on that thread: they end processes, and what
    // they are for is not leaving a leftover engine beside a new one, which is a question
    // this run's first hover asks. What moves here can race the first hover's writes instead
    // — the page cache's folder and this app's temp folder are the tree being walked — and
    // what that can cost is a page rendered again: the cache's index stats a page before it
    // hands one back and drops an entry whose file is gone, so a swept page is a page that
    // is drawn a second time and never a preview answered from nothing.
    let mut housekeeping = trace.clone();
    std::thread::spawn(move || {
        // Whatever a render that was ended mid-flight left in the temp folder goes — the pages
        // this version keeps are not that, and are left where they are so that a document drawn
        // before this run is a read rather than another render.
        engines::document_cache::discard_leftovers();

        // The browser that draws a document keeps its state in a folder of its
        // own, one per run; what earlier runs left behind is cleared away here, before this
        // run has a folder for something to hold.
        engines::webview_preview::clear_stale_profiles();

        housekeeping.step("housekeeping");
    });
    trace.step("housekeeping started");

    // Watch config.ini changes off the hover hot path.
    let config_watch_handle = std::thread::spawn(watch_the_configuration);

    // Start the explorer hook in a separate thread
    let hook_handle = std::thread::spawn(|| {
        shell::explorer_hook::run_explorer_hook();
    });

    // Watch system-wide wheel input so scrolling Explorer refreshes the preview
    // of the item that lands under the parked cursor. **The viewer's hook where there is a viewer**:
    // what a notch does — a pin's zoom, a pin's volume, a model's band, a text preview's scroll — is
    // all of it drawn there, and a hook is a process's own (see `shell::wheel_input`).
    let mut wheel_handle = None;
    if !two_processes {
        wheel_handle = Some(shell::wheel_input::spawn_wheel_watcher());
    }

    // And watch the pin key, which is the one key this app acts on itself: a preview
    // on screen when it is pressed becomes a window of its own. The watch is bound
    // before the thread is started, so the first press is already the configured one.
    shell::key_input::refresh();
    let key_handle = shell::key_input::spawn_key_watcher();
    trace.step("threads");

    // The check for a newer release is asked for here, as the run starts: the row
    // it may put in the menu should be there the first time the menu is opened
    // rather than only after an opening of its own asked for a check. It runs on a
    // thread of its own, so nothing here waits on GitHub — and nothing is asked
    // at all where the checks are switched off (see `check_for_updates`). What the
    // tray loop's own timer and every menu opening ask for are the rest of the run's
    // checks, one period apart; what a check does with its answer is no longer a
    // start-only thing either — a silent install happens wherever the app is idle, and
    // the one that found an update over a pin waits for it (see `the_app_is_idle`).
    app::updates::request_check();
    trace.step("update check");

    // Run the system tray (this blocks until exit), noting the two steps between the launch
    // and the icon the user is waiting for: the window, and the icon that goes in it.
    shell::tray::run_tray(&mut trace);

    // Signal other threads to stop
    RUNNING.store(false, Ordering::SeqCst);
    app::seam::wake_preview_loop();
    app::seam::wake_config_watcher();
    shell::wheel_input::request_stop();
    shell::key_input::request_stop();

    // Ask viewers (serving + detached) to tear down engines/resident cleanly; bounded wait before
    // KILL_ON_JOB_CLOSE reaps any stragglers at process exit.
    if two_processes {
        app::seam::request_shutdown();
        let deadline = Instant::now() + Duration::from_millis(500);
        let self_pid = std::process::id();
        while Instant::now() < deadline && app::seam::any_live_viewer_other_than(self_pid) {
            std::thread::sleep(Duration::from_millis(10));
        }
    }

    // **The preview thread stops before the engines do**: it is the one that owns them and may be
    // inside a call on one of them, so an engine ended while it is still turning would be a
    // teardown racing the work it is tearing down.
    if let Some(preview_handle) = preview_handle {
        let _ = preview_handle.join();
    }

    // The engine thread is joined only when it is idle: a COM call into Office
    // cannot be cancelled, and the app's exit must not wait on one.
    engines::office_render::shutdown();

    // The browser engine is this app's own process tree rather than an application a
    // user may also be working in, so it is ended here: nothing of it should outlive
    // the app.
    engines::webview_preview::shutdown();

    // A pin's PDF viewer holds the same kind of browser tree, and ends with the run too.
    engines::pdf_viewer::shutdown();

    // The mpv a hover's film was loaded into is kept between hovers and is this app's own
    // process: a run that ends leaves nothing of it behind (see `mpv_resident`).
    ui::preview_window::shut_down_the_resident();

    // A clean run has let go of everything it started, so its state file goes with it (see
    // `engine_processes::remove_own_state_file`).
    app::engine_processes::remove_own_state_file();

    // Wait for the threads that end by themselves. The hook is not one of them: every probe
    // it makes crosses into Explorer, and a shell that has stopped answering holds one of
    // those crossings for as long as it likes — which is the wait the Office engine's own
    // thread is not given, for the same reason. It goes with the process.
    drop(hook_handle);
    if let Some(wheel_handle) = wheel_handle {
        let _ = wheel_handle.join();
    }
    let _ = key_handle.join();
    let _ = config_watch_handle.join();

    // Cleanup COM
    unsafe {
        CoUninitialize();
    }
}

fn configure_dpi_awareness() {
    unsafe {
        // Prefer per-monitor v2 to avoid DPI scaling artifacts on layered windows.
        if SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2).is_err() {
            let _ = SetProcessDpiAwareness(PROCESS_PER_MONITOR_DPI_AWARE);
        }
    }
}

fn sync_startup_setting(trace: &mut StartupTrace) {
    // **The file is an instruction, not only a record.** A `run_at_startup=true` is a user who asked
    // for this app to start with Windows, and every way that can come apart while it says so is put
    // right here: the entry removed by a cleaner, the value another tool switched off, the entry
    // naming a copy that has since moved, and the entry that could not be written at all. The same
    // call writes what the machine really holds back into the file, so the tray's row and
    // `config.ini` are never one thing while the machine is another. It is asked again at every
    // opening of the tray menu, where it is three registry reads (see `app::startup`).
    if app::startup::honour_the_configuration() {
        trace.step("startup entry written");
    }

    // And an entry that is there but names another copy of this app is put right, before
    // anything reads it as settled, whether or not the file asks for it: a portable copy run once
    // from a folder of its own, an older version still installed where it put itself, an app moved
    // since — each of them writes its own path into the one entry there is, and that path is what
    // the next logon starts. What it points at is this app's own business, and this is the copy
    // running now; whether it starts at all was answered above.
    if app::startup::repair_startup_entry() {
        trace.step("startup entry repaired");
    }
}

/// The run a viewer has: the preview loop, the one low-level hook a preview keeps, and nothing that
/// watches a listing.
///
/// **This is the process every preview of a run is drawn in.** It renders: the layered window, the pins,
/// the players, the engines, the pages. It does not sense: the Explorer hook, the two key watches, the
/// tray icon and the sweeps of what earlier runs left behind are the tray app's, and none of them is begun
/// here. It was begun by that tray app and is told its pid, which is what every name the seam is known by
/// is made of — the section it maps rather than makes, and the two events its messages are announced on
/// (see `app::seam` and `app::viewer`).
fn run_a_viewer(trace: &mut StartupTrace, tray: u32) {
    // The facts are the tray's from here on. A viewer that cannot find the section has nothing to be told
    // and nothing to tell, and stops rather than standing as a process that draws nothing: the tray's next
    // hover begins another one (see `app::viewer`).
    if !app::seam::join_the_seam_section(tray) {
        return;
    }
    // The rings are the road from here on: every hover, every pin and every notice crosses there
    // rather than through a channel of this process's own.
    app::seam::carry_messages_in_the_rings();
    // And this viewer's own wake event is made before anything can be asked to wake it — the tray
    // opens it by name when a key it swallowed is counted into this window's block (see
    // `app::seam::wake_the_viewer_of`).
    app::seam::note_the_viewers_wake_event();
    trace.step("seam section");

    configure_dpi_awareness();
    trace.step("dpi awareness");

    // A detached window draws its own words — the pin's menus, its caption and its cards — so
    // this process reads the languages of its own, the same read the tray made: the baked files
    // and the folder as they stand, resolved against the same setting.
    lang::boot();
    trace.step("language");

    // The apartment a page's own measurements are taken in before any file is read: a page is laid out by
    // this thread, and a PDF page is rendered through Windows.Data.Pdf and a picture of a format this app
    // has no decoder for is decoded by the codec Windows has (see `run_preview_window`).
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }
    trace.step("com");

    let preview_handle = std::thread::spawn(|| {
        let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(
            ui::preview_window::run_preview_window,
        ));
        // **The preview loop is the viewer.** A loop that unwound out of a tick — or returned while
        // the process was not ending — leaves a viewer process with nothing drawing, no pin it can
        // take down and no message it will ever read, while the tray would still judge it alive by
        // its process handle. Give its block back at rest and end the process, so the tray begins a
        // replacement on the next hover (see `app::viewer`) and no stale pin block outlives the loop
        // (see `seam::owner_is_alive`). The engines it held are reaped when the tray replaces it.
        if outcome.is_err() || (RUNNING.load(Ordering::Acquire) && !app::seam::shutdown_requested())
        {
            app::seam::release_this_block();
            std::process::exit(101);
        }
    });

    // The configuration is watched here too, though only the tray process owns manual-edit
    // detection and publication: this watcher wakes on the tray's generation bumps and wakes the
    // preview loop, which reloads this process's own copy and applies the diff (see
    // `watch_the_configuration` and `pin_detach::detach_the_pinned_window`).
    let config_watch_handle = std::thread::spawn(watch_the_configuration);

    // **The one watch a viewer keeps.** The wheel over a pinned picture, a pinned page, a model's band and
    // a page of text is the low-level hook's rather than the window's — a pin is nobody's keyboard until it
    // is pressed, so Windows hands its notches to Explorer — and that hook is a process's own (see
    // `shell::wheel_input`). The Explorer's hook and the two key watches are exactly what this process does
    // not have.
    // **The pin key is a number the hook reads, and this process's hook reads its own copy.** The mouse
    // half of the pin key (`mouse3` by default) never reaches a keyboard hook, so it is counted here,
    // where the mouse watcher lives — and a viewer that never bound the chords counts nothing at all:
    // the middle press is then a press no window of this app hears, while the `Space` half goes on
    // working because the tray's own keyboard hook was refreshed at its start (see
    // `shell::key_input::refresh`).
    shell::key_input::refresh();
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!(
            "seam: the viewer's pin key is bound {}",
            shell::key_input::pin_key_is_bound() as u8
        );
    }
    let wheel_handle = shell::wheel_input::spawn_wheel_watcher();
    trace.step("threads");

    // And what ends it: the tray app going, which the job it began this process in answers on its own, and
    // the process that began it, waited on for the machine where a job could not be joined (see
    // `app::detach::watch_the_process`).
    app::detach::watch_the_process(tray);

    while RUNNING.load(Ordering::Acquire) && !app::seam::shutdown_requested() {
        app::seam::wait_for_the_viewer_exit();
    }
    RUNNING.store(false, Ordering::SeqCst);
    app::seam::wake_preview_loop();
    app::seam::wake_config_watcher();

    shell::wheel_input::request_stop();

    // **The preview thread stops before the engines do**, because it is the one that owns them and
    // may still be inside a call on one of them.
    let _ = preview_handle.join();

    // The engines are this process's own and are ended with it the way the tray app's are ended with it:
    // nothing of this app's should outlive the window it was begun for.
    engines::office_render::shutdown();
    engines::webview_preview::shutdown();
    engines::pdf_viewer::shutdown();
    ui::preview_window::shut_down_the_resident();

    // A clean run has let go of everything it started, so its state file goes with it (see
    // `engine_processes::remove_own_state_file`).
    app::engine_processes::remove_own_state_file();

    let _ = wheel_handle.join();
    let _ = config_watch_handle.join();

    // Every thread that published into this viewer's block has stopped, so the block goes back to the
    // run at rest: the next viewer claims it again, and no stale pin box or key owner is left in a
    // block whose process has gone (see `app::seam::release_this_block`).
    app::seam::release_this_block();

    unsafe {
        CoUninitialize();
    }
}

/// Watch `config.ini` for changes, off both runs' hot paths.
///
/// **Only the tray process watches the file for hand edits and publishes them.** Both processes used
/// to poll the file's timestamp and reload their own copy, so a viewer that noticed an edit first
/// bumped the generation before the tray had read the file — and the tray's next turn saw the new
/// generation, refreshed its timestamp and never reloaded, leaving its own copy behind the file for
/// the rest of the run. Now the tray owns that road, and a viewer only answers the generation bump:
/// the preview loop reloads its own copy and applies the diff, while this watcher refreshes the
/// bindings that read the configuration.
///
/// The tray's wait is the folder's own change notification beside the config-changed event, so a
/// hand edit is answered as soon as Windows reports the folder changing and no thread polls a
/// `fs::metadata` a second apart. A folder watch that cannot be created falls back to a one-second
/// timeout on the event; shutdown wakes the event immediately, and the notification handle is closed
/// when the watcher ends (see `FolderChangeWatch`).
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

        // A generation bump that landed while this thread was busy is settled before it sleeps
        // again; a viewer's loop reloads the configuration from it and a tray's read is current.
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
                // A watch that cannot be re-armed is dropped and the timed event wait takes
                // over, rather than leaving a handle that signals every wait.
                folder_watch = None;
            }
        }

        // Let the top of the loop settle a generation change before considering a hand edit.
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
        // A publication that won the race after this wait's first check: its generation bump is
        // the edit this timestamp came from, and letting the top of the loop take it keeps our
        // own save from being read as a hand edit.
        if app::seam::config_generation() != last_gen {
            drop(config);
            continue;
        }
        last_modified = modified;

        let changed = config.reload_from_disk_keeping_our_own_levels();
        // External manual `config.ini` edit: notify viewers via generation + `ConfigChanged`,
        // bumping under the lock so a watcher woken by our own save cannot mistake it for a hand
        // edit before the new generation is visible.
        last_gen = app::seam::bump_config_generation();
        drop(config);
        app::seam::send_preview(app::seam::PreviewMessage::ConfigChanged);
        app::seam::wake_config_watcher();
        app::seam::wake_tray();

        // Lock released first: the message a publish sends locks `CONFIG` again.
        if changed.0 {
            ui::preview_window::publish_tray_volume(false);
        }
        if changed.1 {
            ui::preview_window::publish_tray_volume(true);
        }

        shell::key_input::refresh();
    }
}

/// The `config.ini` timestamp as the configuration watcher compares it.
fn config_modified(path: &Option<PathBuf>) -> Option<std::time::SystemTime> {
    path.as_ref()
        .and_then(|path| fs::metadata(path).ok())
        .and_then(|meta| meta.modified().ok())
}

/// The config folder's change notification, closed when the watcher drops it.
struct FolderChangeWatch(HANDLE);

impl Drop for FolderChangeWatch {
    fn drop(&mut self) {
        let _ = unsafe { FindCloseChangeNotification(self.0) };
    }
}

/// Start watching the folder `config.ini` sits in for writes, renames and size changes.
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
