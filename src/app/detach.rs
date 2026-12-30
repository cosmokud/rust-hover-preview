//! Detach Mode: a pin that becomes a window of its own instead of a pin of the tray's.
//!
//! INVARIANT: a pin is one window plus one set of process-wide singletons — state, bubble, film
//! host, chrome strips, player, thumbnail (`src/ui/preview_window/pin_window.rs::PIN_STATE` and
//! the statics of each `pin_*.rs` beside it). Detaching is not a second pin in the same process:
//! this pin's viewer stops serving hovers and stands as its own window, and the tray spawns a
//! fresh viewer for hovers (`src/app/viewer.rs`,
//! `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`).

use std::ffi::OsString;
use std::sync::atomic::{AtomicBool, AtomicU32, AtomicU8, Ordering};

use windows::Win32::Foundation::{CloseHandle, BOOL};

/// Command-line switch `--viewer <tray-pid>`: this process draws for the already-running tray run
/// named by the pid. `join_the_seam_section` stores that pid in `THE_RUN`, so every seam name is
/// built from it (`src/app/seam.rs::the_seam_name`); see `parse`.
pub(crate) const VIEWER: &str = "--viewer";

/// How this process was started (`startup_mode`).
#[derive(PartialEq, Debug)]
pub(crate) enum Startup {
    /// Tray app: no switch of ours on the command line.
    Tray,
    /// Elevated helper (`--apply-elevated-start on|off`, `src/app/startup.rs::ELEVATE_SWITCH`): the
    /// one startup write a token without elevation cannot make — the logon scheduled task for
    /// `Run as Administrator` (`src/app/startup.rs`) — then exits: no tray, no viewer, no instance.
    Elevated(crate::app::startup::Applied),
    /// Viewer for the run named by the tray pid: draws every preview, owns no Explorer listing or
    /// hooks (`src/app/viewer.rs`, `src/main.rs::run_a_viewer`).
    Viewer(u32),
    /// `--viewer` with no valid tray pid, or `--apply-elevated-start` with a missing/unknown word:
    /// nothing starts rather than a wrong process (a second tray icon or an unrequested write).
    Refused,
}

/// Whether this process is a detached window; published atomic so ticks and hooks ask lock-free.
static DETACHED_HERE: AtomicBool = AtomicBool::new(false);

/// Tri-state for this detached window's own `Always on Top` while `Always on Top` does not reach
/// it (`config.pin_always_on_top_affect_detached_window` off): `0` = not remembered (`None`),
/// `1` = off, `2` = on.
static DETACHED_ALWAYS_ON_TOP: AtomicU8 = AtomicU8::new(0);

/// Per-kind levels a detached window plays at, kept in the window's own process: seeded when the
/// pin detaches (`remember_the_detached_windows_volume`) and moved only by that window's own knob
/// (`remember_the_detached_windows_level`). `NO_DETACHED_VOLUME` = not detached or nothing
/// remembered for that kind -> caller falls back to the config setting.
/// UNIT: percent `0..=100`, clamped with `.min(100)` on write.
const NO_DETACHED_VOLUME: u32 = u32::MAX;
static DETACHED_VIDEO_VOLUME: AtomicU32 = AtomicU32::new(NO_DETACHED_VOLUME);
static DETACHED_AUDIO_VOLUME: AtomicU32 = AtomicU32::new(NO_DETACHED_VOLUME);

fn detached_volume_slot(audio: bool) -> &'static AtomicU32 {
    if audio {
        &DETACHED_AUDIO_VOLUME
    } else {
        &DETACHED_VIDEO_VOLUME
    }
}

/// The level a detached window of the named kind plays at — `audio = true` is `Volume → Audio`,
/// `audio = false` is `Volume → Video` — or `None` when this process is not detached or no level
/// is remembered for that kind (callers fall back to `config.video_volume`/`config.audio_volume`).
pub(crate) fn detached_volume(audio: bool) -> Option<u32> {
    if !is_detached() {
        return None;
    }
    let stored = detached_volume_slot(audio).load(Ordering::Acquire);
    (stored != NO_DETACHED_VOLUME).then_some(stored)
}

/// Seed both levels at detach: the pin's own level for the kind it was playing, and the setting's
/// (or the pin's kept level) for the other kind. XREF:
/// `src/ui/preview_window/pin_chrome_layout.rs::pin_level_for`, called from
/// `detach_the_pinned_window`.
pub(crate) fn remember_the_detached_windows_volume(video: u32, audio: u32) {
    DETACHED_VIDEO_VOLUME.store(video.min(100), Ordering::Release);
    DETACHED_AUDIO_VOLUME.store(audio.min(100), Ordering::Release);
}

/// Record a level moved by the detached window's own volume control: that window alone — no
/// setting written, no other window told. UNIT: percent, clamped `<= 100`.
pub(crate) fn remember_the_detached_windows_level(audio: bool, level: u32) {
    detached_volume_slot(audio).store(level.min(100), Ordering::Release);
}

/// How this process was started, parsed from its own command line (`argv[1..]`).
pub(crate) fn startup_mode() -> Startup {
    parse(std::env::args_os().skip(1))
}

fn parse(args: impl IntoIterator<Item = OsString>) -> Startup {
    // Elevated helper is a separate launch kind, not a mode of this one: it performs one write and
    // exits; none of the roads below apply.
    let arguments: Vec<OsString> = args.into_iter().collect();

    if arguments
        .iter()
        .any(|arg| arg.to_str() == Some(crate::app::startup::ELEVATE_SWITCH))
    {
        // Missing/unknown helper word: refuse rather than fall through to a second tray icon.
        return crate::app::startup::helper_request(arguments.iter().cloned())
            .map_or(Startup::Refused, Startup::Elevated);
    }

    let mut args = arguments.into_iter();
    let mut a_viewer_was_asked_for = false;
    let mut viewer: Option<u32> = None;

    while let Some(arg) = args.next() {
        if arg.to_str() == Some(VIEWER) {
            a_viewer_was_asked_for = true;
            viewer = args
                .next()
                .and_then(|value| value.into_string().ok())
                .and_then(|value| value.parse().ok());
        }
    }

    if a_viewer_was_asked_for {
        return viewer.map_or(Startup::Refused, Startup::Viewer);
    }

    Startup::Tray
}

/// Whether this process's pin has been detached into a window of its own (`DETACHED_HERE`).
pub(crate) fn is_detached() -> bool {
    DETACHED_HERE.load(Ordering::Acquire)
}

/// Mark this process as a standalone detached window for the rest of its lifetime; never cleared in
/// production (tests reset via `forget_this_window_is_its_own`).
pub(crate) fn this_window_is_its_own() {
    DETACHED_HERE.store(true, Ordering::Release);
}

/// Whether this detached window was last told to stay always on top, or `None` where nothing is
/// remembered yet (`DETACHED_ALWAYS_ON_TOP` decoding).
pub(crate) fn detached_always_on_top() -> Option<bool> {
    match DETACHED_ALWAYS_ON_TOP.load(Ordering::Acquire) {
        0 => None,
        1 => Some(false),
        _ => Some(true),
    }
}

/// Record this detached window's own `Always on Top` answer, read back by
/// `src/ui/preview_window/pin_lifecycle.rs::pin_always_on_top_for` when
/// `config.pin_always_on_top_affect_detached_window` is off.
pub(crate) fn remember_the_detached_windows_always_on_top(always_on_top: bool) {
    DETACHED_ALWAYS_ON_TOP.store(if always_on_top { 2 } else { 1 }, Ordering::Release);
}

#[cfg(test)]
/// Test-only: reset the detached flag, remembered always-on-top and both volume latches.
pub(crate) fn forget_this_window_is_its_own() {
    DETACHED_HERE.store(false, Ordering::Release);
    DETACHED_ALWAYS_ON_TOP.store(0, Ordering::Release);
    DETACHED_VIDEO_VOLUME.store(NO_DETACHED_VOLUME, Ordering::Release);
    DETACHED_AUDIO_VOLUME.store(NO_DETACHED_VOLUME, Ordering::Release);
}

/// Ask this process to end: clear `crate::RUNNING` and wake the process-local viewer-exit event
/// (`src/app/seam.rs::wake_the_viewer_exit`) so the main loop exits. Called when a detached
/// window's pin closes with no repin owed (`src/ui/preview_window/detach_open.rs::settle`) and
/// when the watched tray exits (`watch_the_process`).
pub(crate) fn the_process_may_go() {
    crate::RUNNING.store(false, Ordering::SeqCst);
    crate::app::seam::wake_the_viewer_exit();
}

/// End this viewer process when `parent` (the tray pid) exits; always installed by
/// `src/main.rs::run_a_viewer` because the tray job's `KILL_ON_JOB_CLOSE` is best-effort
/// (`src/app/engine_processes.rs::adopt` can refuse a viewer already in a non-nestable job).
///
/// Spawns a thread that opens `parent` with `PROCESS_SYNCHRONIZE`; an `OpenProcess` failure ends
/// this process at once, else it waits `u32::MAX` (`INFINITE`), closes the handle, and ends it.
pub(crate) fn watch_the_process(parent: u32) {
    use windows::Win32::System::Threading::{
        OpenProcess, WaitForSingleObject, PROCESS_SYNCHRONIZE,
    };

    std::thread::spawn(move || {
        // SAFETY: minimal access for a wait on the tray pid this viewer was started for; failure
        // (process gone or access denied) ends this process rather than blocking for ever.
        let process = unsafe { OpenProcess(PROCESS_SYNCHRONIZE, BOOL(0), parent) };
        let Ok(process) = process else {
            the_process_may_go();
            return;
        };
        // SAFETY: waits on a handle owned by this thread until `INFINITE`, then closes it once.
        unsafe {
            let _ = WaitForSingleObject(process, u32::MAX);
            let _ = CloseHandle(process);
        }
        the_process_may_go();
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    fn arguments(line: &[&str]) -> Vec<OsString> {
        line.iter().map(OsString::from).collect()
    }

    #[test]
    fn a_launch_with_no_switch_of_ours_on_it_is_the_tray_app() {
        assert_eq!(parse(arguments(&[])), Startup::Tray);
        assert_eq!(parse(arguments(&["--verbose"])), Startup::Tray);
    }

    #[test]
    fn the_elevated_helper_is_a_launch_of_its_own_kind() {
        use crate::app::startup::{Applied, ELEVATE_SWITCH};

        assert_eq!(
            parse(arguments(&[ELEVATE_SWITCH, "on"])),
            Startup::Elevated(Applied::TurnOn)
        );
        assert_eq!(
            parse(arguments(&[ELEVATE_SWITCH, "off"])),
            Startup::Elevated(Applied::TurnOff)
        );
        // CONTRACT: missing/unknown helper word -> `Refused`, never `Tray` (must not stand as a
        // second tray icon).
        assert_eq!(parse(arguments(&[ELEVATE_SWITCH])), Startup::Refused);
        assert_eq!(
            parse(arguments(&[ELEVATE_SWITCH, "maybe"])),
            Startup::Refused
        );
        // Other launches stay as before: no switch is `Tray`, `--viewer 7` is `Viewer(7)`.
        assert_eq!(parse(arguments(&[])), Startup::Tray);
        assert_eq!(parse(arguments(&["--viewer", "7"])), Startup::Viewer(7));
    }

    #[test]
    fn the_detached_windows_always_on_top_is_remembered_and_forgotten_with_the_flag() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();

        assert_eq!(
            detached_always_on_top(),
            None,
            "nothing has been remembered for a fresh window"
        );
        remember_the_detached_windows_always_on_top(false);
        assert_eq!(detached_always_on_top(), Some(false));
        remember_the_detached_windows_always_on_top(true);
        assert_eq!(detached_always_on_top(), Some(true));

        forget_this_window_is_its_own();
        assert_eq!(
            detached_always_on_top(),
            None,
            "a window that is no longer its own forgets the answer as well"
        );
    }

    #[test]
    fn a_viewer_names_the_run_it_draws_for() {
        assert_eq!(
            parse(arguments(&["--viewer", "4242"])),
            Startup::Viewer(4242)
        );
    }

    #[test]
    fn a_viewer_that_names_no_run_begins_nothing() {
        assert_eq!(parse(arguments(&["--viewer"])), Startup::Refused);
        assert_eq!(
            parse(arguments(&["--viewer", "not a pid"])),
            Startup::Refused
        );
        assert_eq!(parse(arguments(&["--viewer", ""])), Startup::Refused);
    }
}
