//! Viewer role: the one process per run that draws every preview (preview loop, low-level wheel
//! hook, media, engines); the tray process renders nothing.
//!
//! INVARIANT: run role is fixed at start-up (`src/main.rs::main`: tray vs `run_a_viewer`) and never
//! changes. Tray owns the listing (Explorer hook, keyboard hook, tray icon, startup sweeps); viewer
//! owns every pixel. Between them cross the seam's two rings and facts (`src/app/seam.rs`), so
//! preview media stays open in the process drawing it when a pin detaches instead of a second
//! process re-reading the file (`src/app/detach.rs`).
//!
//! A run outlives its viewer and may spawn more than one:
//! - serving viewer died -> the next show calls `make_sure_a_viewer_is_standing` before queueing
//!   (`src/app/seam.rs::send_preview`);
//! - serving viewer detached with its pin into a window of its own -> `another_viewer_is_owed`
//!   spawns a replacement immediately (`TrayMessage::ViewerDetached` handled in
//!   `src/shell/explorer_hook/main_loop.rs::answer_what_the_preview_side_asked`);
//! - no viewer can start (`begin_the_viewer` false, or seam section not open) -> single-process
//!   fallback: this process runs `ui::preview_window::run_preview_window` on its own channel, as
//!   before the split, and never asks for a viewer again (`src/main.rs::main`).

use std::os::windows::io::IntoRawHandle;
use std::sync::atomic::{AtomicIsize, AtomicU64, Ordering};
use std::sync::Mutex;
use std::time::{Duration, Instant};

use once_cell::sync::Lazy;
use windows::Win32::Foundation::{CloseHandle, HANDLE, WAIT_OBJECT_0, WAIT_TIMEOUT};
use windows::Win32::System::Threading::{GetProcessId, WaitForSingleObject};

/// Bound for a just-spawned viewer to signal its preview-ready event (`wait_for_a_viewer`).
/// UNIT: duration. Lapsing at startup (`begin_the_viewer`) falls back to single-process previews;
/// on a replacement (`begin_the_viewer_again`) the silent viewer is discarded and the next show
/// retries — a slow machine loses the second process, never the previews.
const THE_VIEWER_ANSWERS_IN: Duration = Duration::from_secs(3);

/// Minimum interval between viewer spawn attempts (`begin_one` claims `NEXT_ATTEMPT` before
/// spawning). WHY: a viewer that dies during startup would otherwise be spawned once per hover at
/// pointer pace. Both spawn roads (hover + detach notice) share this gate, so together they begin
/// at most one viewer per `RESPITE`.
const RESPITE: Duration = Duration::from_secs(1);

/// Handle (as `isize`, `0` = none) of the viewer process the tray last spawned; lock-free for the
/// hover/send path (`the_viewer_is_standing`).
///
/// INVARIANT: the recorded handle stays open; `CloseHandle` only runs on a handle already swapped
/// out (`keep_the_handle`/`forget_the_handle`). WHY a handle, not a pid: the handle pins the pid
/// against reuse, and `WaitForSingleObject(h, 0)` probes liveness without a lock.
/// GOTCHA: distinct from `src/app/seam.rs::THE_VIEWER` (a `u32` pid published via
/// `seam::note_the_viewer_process` for `seam::window_is_a_viewers`).
static THE_VIEWER: AtomicIsize = AtomicIsize::new(0);

/// Generation guard for viewer spawn/commit/abort. `begin_one` claims a new `generation`;
/// `commit_generation`/`abort_generation` act only while their generation is current, so a
/// timed-out readiness wait (`THE_VIEWER_ANSWERS_IN`) cannot clobber a newer viewer spawned after
/// `RESPITE`.
///
/// UNIT: `generation` wraps (`wrapping_add`); `active_pid` is the current generation's viewer pid
/// (`0` once cleared).
#[derive(Default)]
struct ViewerCoordinator {
    generation: u64,
    active_pid: u32,
}

impl ViewerCoordinator {
    fn claim_generation(&mut self, pid: u32) -> u64 {
        self.generation = self.generation.wrapping_add(1);
        self.active_pid = pid;
        self.generation
    }

    fn is_current(&self, generation: u64) -> bool {
        self.generation == generation
    }

    fn clear_if_current(&mut self, generation: u64) -> bool {
        if self.generation != generation {
            return false;
        }
        self.active_pid = 0;
        true
    }
}

static VIEWER_COORDINATOR: Lazy<Mutex<ViewerCoordinator>> =
    Lazy::new(|| Mutex::new(ViewerCoordinator::default()));

/// Clock origin for the `RESPITE` attempt interval; `NEXT_ATTEMPT` is milliseconds elapsed since
/// this instant.
static THE_CLOCK: Lazy<Instant> = Lazy::new(Instant::now);
/// Earliest next spawn attempt, ms since `THE_CLOCK` (`0` = due); claimed by atomic CAS in
/// `begin_one`.
static NEXT_ATTEMPT: AtomicU64 = AtomicU64::new(0);

/// Spawn the viewer this run draws through and answer whether one is standing (signalled ready
/// within `THE_VIEWER_ANSWERS_IN`).
///
/// CONTRACT: called once by `src/main.rs::main` before publishing threads start, only when the seam
/// section opened. `false` -> single-process fallback: the run draws its own previews and never
/// asks for a viewer again (main does not call `carry_messages_in_the_rings`).
/// INVARIANT: a spawned process is not yet a standing viewer; only the readiness event it signals
/// after joining the section proves it reads the rings (`src/app/seam.rs::preview_ready_event`).
/// Without that proof, publishing the session's hovers would queue them into a ring nobody reads.
pub(crate) fn begin_the_viewer() -> bool {
    let Some((mut child, generation)) = begin_one(false) else {
        return false;
    };

    if !wait_for_a_viewer(child.id(), THE_VIEWER_ANSWERS_IN) {
        // Kill/reap a viewer that never answered: it draws nothing and its preview loop is useless
        // to this run. `abort_generation(..., false)` resets `seam`'s viewer pid to 0 (no handle
        // was committed yet), so the hook judges presses by this process's own windows
        // (`src/app/seam.rs::window_is_a_viewers`).
        discard_the_viewer(&mut child);
        abort_generation(generation, false);
        return false;
    }

    commit_generation(generation, child)
}

/// Wait up to `bound` for viewer `viewer`'s preview-ready event and close the handle this call
/// opened (`src/app/seam.rs::preview_ready_event`).
///
/// CONTRACT: `preview_ready_event` opens/creates the named event for `viewer`; the viewer process
/// keeps its creating handle for life (`seam::note_the_preview_loop_is_up`), so this wait handle is
/// this call's to close. `false` if the event cannot be opened or the wait times out.
fn wait_for_a_viewer(viewer: u32, bound: Duration) -> bool {
    let event = crate::app::seam::preview_ready_event(viewer);
    if event.is_invalid() {
        return false;
    }

    // SAFETY: event handle owned by this call; `WaitForSingleObject` only waits on it for `bound`
    // ms.
    let answered = unsafe { WaitForSingleObject(event, bound.as_millis() as u32) == WAIT_OBJECT_0 };

    // SAFETY: handle opened above, owned only by this call, closed exactly once.
    unsafe {
        let _ = CloseHandle(event);
    }
    answered
}

/// Handle `TrayMessage::ViewerDetached(pid)`: the serving viewer's pin became a window of its own,
/// so begin a replacement serving viewer for the run's hovers.
///
/// CONTRACT: called from the tray/hook side that drains the notice
/// (`src/shell/explorer_hook/main_loop.rs::answer_what_the_preview_side_asked`); spawn + readiness
/// wait run on a spawned thread so the hook loop never blocks for a process start-up.
/// `pid` is recorded in the detached-viewer ring (`seam::note_a_detached_viewer`) so
/// `seam::window_is_a_viewers` keeps treating its windows as this app's.
pub(crate) fn another_viewer_is_owed(pid: u32) {
    // Single-process fallback: no rings in use, so no viewer is owed; a viewer would read a ring
    // nothing publishes into (`src/app/seam.rs::the_rings_are_the_road`).
    if !crate::app::seam::the_rings_are_the_road() {
        return;
    }

    // Record the detached viewer pid before spawning: its window stays this app's own for press
    // classification (`src/app/seam.rs::window_is_a_viewers`).
    crate::app::seam::note_a_detached_viewer(pid);

    std::thread::spawn(begin_the_viewer_again);
}

/// Spawn-thread body of `another_viewer_is_owed`: re-check the need and the `RESPITE` gate, spawn
/// one viewer, wait for readiness, then commit or discard it.
fn begin_the_viewer_again() {
    // A hover may have already spawned the serving viewer (`seam::send_preview` ->
    // `make_sure_a_viewer_is_standing`): spawning here too would give two viewers reading one
    // ring. `begin_one` shares the `RESPITE` gate with that road; the next hover retries
    // (`the_viewer_has_left`, `an_attempt_is_due`).
    if (the_viewer_is_standing() && !crate::app::seam::the_viewer_has_left())
        || !an_attempt_is_due()
    {
        return;
    }

    // `begin_one` records the new process as the run's viewer before the readiness wait: hovers
    // landing meanwhile queue in the preview ring for the one process that reads it.
    let Some((mut child, generation)) = begin_one(true) else {
        return;
    };

    if wait_for_a_viewer(child.id(), THE_VIEWER_ANSWERS_IN) {
        let _ = commit_generation(generation, child);
        return;
    }

    // Silent viewer draws nothing: trace before killing (`note_a_silent_replacement`), kill/reap
    // it, and clear recorded pid/handle only if no newer generation superseded this attempt. The
    // next show retries (`make_sure_a_viewer_is_standing`).
    note_a_silent_replacement(child.id());
    discard_the_viewer(&mut child);
    abort_generation(generation, true);
}

/// Trace the startup road choice under `RHP_SEAM_TRACE`: seam rings + viewer process when
/// `two_processes`, else this process's own channel and preview thread. Called from
/// `src/main.rs::main` with `begin_the_viewer`'s answer.
pub(crate) fn note_the_road(two_processes: bool) {
    if std::env::var_os("RHP_SEAM_TRACE").is_none() {
        return;
    }

    if two_processes {
        eprintln!("seam: a viewer answered, the rings are the road");
    } else {
        eprintln!("seam: no viewer answered, this process draws its own previews");
    }
}

/// Ensure a serving viewer exists before a show is queued; spawn a replacement when the recorded
/// viewer died or detached into its own window.
///
/// CONTRACT: called only from `src/app/seam.rs::send_preview` on ring-path shows (`Show`,
/// `ShowKeyboard`, `Pin`). Commits immediately without waiting for readiness (WHY: runs on the
/// hover/send path, which must not block on a process start-up; the show waits in the ring). No
/// user-visible error on viewer death; the next hover retries.
pub(crate) fn make_sure_a_viewer_is_standing() {
    // GOTCHA: standing is not serving. A viewer whose pin detached into its own window keeps a
    // live handle but stops reading the run's preview ring; `seam::the_viewer_has_left` catches
    // that case, otherwise the handle check alone would leave every hover queued for nobody.
    if (the_viewer_is_standing() && !crate::app::seam::the_viewer_has_left())
        || !an_attempt_is_due()
    {
        return;
    }

    let Some((child, generation)) = begin_one(true) else {
        return;
    };

    note_a_replacement(child.id());
    let _ = commit_generation(generation, child);
}

/// Spawn one viewer and record it as the run's viewer process; `None` when `recheck_standing` and
/// a standing serving viewer exists, when an attempt happened less than `RESPITE` ago, or when
/// spawning failed.
///
/// CONTRACT: re-checks standing and claims the `RESPITE` slot under `VIEWER_COORDINATOR` (CAS on
/// `NEXT_ATTEMPT`), so the hover and detach roads cannot spawn two viewers. GOTCHA: the slot stays
/// claimed when `current_exe`/`spawn` fails (a failed attempt consumes the interval).
/// ORDER: spawn -> `engine_processes::adopt` -> `claim_generation` ->
/// `seam::note_the_viewer_process`.
fn begin_one(recheck_standing: bool) -> Option<(std::process::Child, u64)> {
    let mut coord = VIEWER_COORDINATOR
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    if recheck_standing && the_viewer_is_standing() && !crate::app::seam::the_viewer_has_left() {
        return None;
    }

    let now = THE_CLOCK.elapsed().as_millis() as u64;
    let due = NEXT_ATTEMPT.load(Ordering::Acquire);
    let claim = now + RESPITE.as_millis() as u64;
    if now < due
        || NEXT_ATTEMPT
            .compare_exchange(due, claim, Ordering::AcqRel, Ordering::Acquire)
            .is_err()
    {
        return None;
    }

    let exe = std::env::current_exe().ok()?;
    let child = crate::app::engine_processes::hidden_command(exe)
        // `--viewer <tray_pid>`: the viewer joins the tray's seam section and opens its named
        // events from this pid (`src/app/detach.rs::parse`, `src/app/seam.rs::the_seam_name`).
        .arg(crate::app::detach::VIEWER)
        .arg(std::process::id().to_string())
        .spawn()
        .ok()?;

    // Put the viewer in this app's job object so it dies with the tray (a viewer with no tray
    // would be a window nothing closes); `adopt` is best-effort (`engine_processes::adopt`).
    crate::app::engine_processes::adopt(child.id());
    let generation = coord.claim_generation(child.id());
    // The pid `seam::window_is_a_viewers` judges the tray-side windows by.
    crate::app::seam::note_the_viewer_process(child.id());

    Some((child, generation))
}

/// Install `child`'s handle into `THE_VIEWER` if `generation` is still current; otherwise kill and
/// reap the superseded `child` and answer `false`.
fn commit_generation(generation: u64, mut child: std::process::Child) -> bool {
    let coord = VIEWER_COORDINATOR
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    if !coord.is_current(generation) {
        drop(coord);
        discard_the_viewer(&mut child);
        return false;
    }
    keep_the_handle(child);
    true
}

/// Clear the recorded viewer state only if `generation` is still current: publish
/// `seam::note_the_viewer_process(0)` and, when `forget_handle`, close/drop the recorded handle
/// (`forget_the_handle`). A stale generation is ignored so a timed-out attempt cannot clear a newer
/// viewer.
fn abort_generation(generation: u64, forget_handle: bool) {
    let mut coord = VIEWER_COORDINATOR
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    if !coord.clear_if_current(generation) {
        return;
    }
    crate::app::seam::note_the_viewer_process(0);
    if forget_handle {
        forget_the_handle();
    }
}

/// Install `child`'s raw handle into `THE_VIEWER`, close the previous handle, and reap the old
/// viewer if it exited.
///
/// GOTCHA: `Child::into_raw_handle` transfers ownership without closing the handle (dropping
/// `Child` would close it); the old handle is closed only after the swap. A still-alive old viewer
/// (`WAIT_TIMEOUT`) is a detached window owning its engines/pins — not reaped here. An exited one
/// has pid/creation time read before close so `reap_the_dead_viewer` guards against pid reuse.
fn keep_the_handle(child: std::process::Child) {
    let handle = child.into_raw_handle() as isize;
    let before = THE_VIEWER.swap(handle, Ordering::AcqRel);
    if before == 0 {
        return;
    }

    let old_handle = HANDLE(before as *mut core::ffi::c_void);
    // SAFETY: `old_handle` is a process handle owned by this process; a zero-time wait only probes
    // whether it has exited.
    let exited = unsafe { WaitForSingleObject(old_handle, 0) == WAIT_OBJECT_0 };
    let (old_pid, old_created) = if exited {
        // SAFETY: same owned handle, still open until closed below.
        let pid = unsafe { GetProcessId(old_handle) };
        let created = crate::app::engine_processes::creation_time_of_handle(old_handle);
        (pid, created)
    } else {
        // A viewer that has become a window of its own is still alive and still owns its
        // engines and its detached pins: what it holds is not this run's to reap.
        (0, None)
    };

    // SAFETY: handle recorded before the swap, owned by this process and no longer referenced.
    unsafe {
        let _ = CloseHandle(old_handle);
    }

    if exited && old_pid != 0 {
        reap_the_dead_viewer(old_pid, old_created);
    }
}

/// Kill a discarded viewer (timed out, superseded), wait for it to exit, and reap its leftovers
/// only when it is confirmed gone.
///
/// ORDER: `process_created(pid)` is read before `kill()` so the reaping guard has the original
/// creation time. CONTRACT: reaping runs only when `child.wait()` succeeded and
/// `!is_running_match(pid, created)`.
fn discard_the_viewer(child: &mut std::process::Child) {
    let pid = child.id();
    let created = crate::app::engine_processes::process_created(pid);
    let _ = child.kill();
    let waited = child.wait().is_ok();
    if waited && !crate::app::engine_processes::is_running_match(pid, created) {
        reap_the_dead_viewer(pid, created);
    }
}

/// Reap a viewer confirmed dead: end its recorded engines (Office, LibreOffice, players,
/// converters) and drop/rewrite its `<pid>.state` record (`engine_processes::reap_run`), end its
/// WebView2 browser trees (`end_browsers_started_by_run`), and delete its WebView2 profiles
/// (`webview_preview::remove_profile_for_pid`), so nothing lingers until tray exit.
/// CONTRACT: `pid == 0` is a no-op.
fn reap_the_dead_viewer(pid: u32, created: Option<u64>) {
    if pid == 0 {
        return;
    }
    crate::app::engine_processes::reap_run(pid, created);
    crate::app::engine_processes::end_browsers_started_by_run(pid, created);
    crate::engines::webview_preview::remove_profile_for_pid(pid);
}

/// Swap `THE_VIEWER` to `0` and close the previously recorded handle (if any). Closing the handle
/// does not touch the process; the next hover spawns a replacement
/// (`make_sure_a_viewer_is_standing`).
fn forget_the_handle() {
    let before = THE_VIEWER.swap(0, Ordering::AcqRel);
    if before == 0 {
        return;
    }

    // SAFETY: handle swapped out of `THE_VIEWER`, owned by this process and no longer referenced;
    // `CloseHandle` on a process handle does not terminate the process.
    unsafe {
        let _ = CloseHandle(HANDLE(before as *mut core::ffi::c_void));
    }
}

/// Whether the recorded viewer handle refers to a live process (`WaitForSingleObject(h, 0)`).
/// CONTRACT: handle `0` -> `false`; `WAIT_TIMEOUT` means the process is still running.
fn the_viewer_is_standing() -> bool {
    let handle = THE_VIEWER.load(Ordering::Acquire);
    if handle == 0 {
        return false;
    }

    // SAFETY: process handle owned by this process; a zero-time wait only probes liveness.
    unsafe { WaitForSingleObject(HANDLE(handle as *mut core::ffi::c_void), 0) == WAIT_TIMEOUT }
}

/// Whether `RESPITE` has elapsed since the last spawn attempt's claim (`NEXT_ATTEMPT`).
fn an_attempt_is_due() -> bool {
    (THE_CLOCK.elapsed().as_millis() as u64) >= NEXT_ATTEMPT.load(Ordering::Acquire)
}

/// Trace a replacement spawn under `RHP_SEAM_TRACE` (the only signal for a viewer that keeps
/// dying).
fn note_a_replacement(pid: u32) {
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: the viewer had gone, {pid} begun in its place");
    }
}

/// Trace, under `RHP_SEAM_TRACE`, a replacement that never answered readiness and was killed.
fn note_a_silent_replacement(pid: u32) {
    if std::env::var_os("RHP_SEAM_TRACE").is_some() {
        eprintln!("seam: {pid} begun in the viewer's place answered nothing, killed");
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// CONTRACT: `ViewerCoordinator` generation guard — a timed-out attempt (gen 1) cannot clear or
    /// overwrite a newer committed viewer (gen 2); only the current generation clears `active_pid`.
    #[test]
    fn timed_out_respawn_cannot_clobber_newer_viewer_generation() {
        let mut coord = ViewerCoordinator::default();

        // Thread A spawns viewer 101 (gen 1) and enters its `THE_VIEWER_ANSWERS_IN` wait.
        let gen1 = coord.claim_generation(101);
        assert!(coord.is_current(gen1));
        assert_eq!(coord.active_pid, 101);

        // After `RESPITE`, a hover spawns viewer 202 (gen 2) and commits it.
        let gen2 = coord.claim_generation(202);
        assert!(coord.is_current(gen2));
        assert!(!coord.is_current(gen1));
        assert_eq!(coord.active_pid, 202);

        // At its deadline, thread A's gen 1 times out and aborts: rejected as stale.
        assert!(!coord.clear_if_current(gen1));
        assert_eq!(coord.active_pid, 202);
        assert!(coord.is_current(gen2));

        // Only gen 2 may clear active_pid.
        assert!(coord.clear_if_current(gen2));
        assert_eq!(coord.active_pid, 0);
    }
}
