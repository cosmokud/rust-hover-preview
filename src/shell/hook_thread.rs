//! Thread owning a low-level hook (`SetWindowsHookExW`) and its message pump.
//!
//! WHY: the system calls a low-level hook procedure on the thread that installed it, so that
//! thread must keep dispatching messages for the life of the process. Callers:
//! `src/shell/key_input.rs::KEY_THREAD` (`WH_KEYBOARD_LL`) and
//! `src/shell/wheel_input.rs::WHEEL_THREAD` (`WH_MOUSE_LL`); neither has another pump, and the
//! message loop is all this thread does once the hook is in.

use std::sync::atomic::{AtomicBool, AtomicU32, Ordering};
use std::time::Duration;
use windows::Win32::Foundation::{HINSTANCE, LPARAM, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::WindowsAndMessaging::{
    GetMessageW, PeekMessageW, PostThreadMessageW, SetWindowsHookExW, UnhookWindowsHookEx,
    HOOKPROC, MSG, PM_NOREMOVE, WINDOWS_HOOK_ID, WM_QUIT,
};

/// Per-thread hook state shared between the pump thread and its starter/stopper: the published
/// thread id (0 until ready) and a stop flag covering the install-retry window.
///
/// INVARIANT: `thread_id` stays 0 until `SetWindowsHookExW` succeeded and the thread's message
/// queue exists (`run`), so `spawn`'s wait cannot read a thread still retrying its install — or
/// one that just gave up — as ready, and `request_stop` cannot post to a thread with no queue.
/// INVARIANT: a stop asked for while `thread_id` was still 0 is not lost. `request_stop` stores
/// `stop_requested` then loads `thread_id`; `run` stores `thread_id` then loads `stop_requested`
/// (both `SeqCst`), so at least one side sees the other. Without it a shutdown in the retry
/// window would leave the thread parked in `GetMessageW` forever while `main` joined it.
pub(crate) struct HookThread {
    thread_id: AtomicU32,
    stop_requested: AtomicBool,
}

impl HookThread {
    pub(crate) const fn new() -> Self {
        Self {
            thread_id: AtomicU32::new(0),
            stop_requested: AtomicBool::new(false),
        }
    }

    /// Spawns `run` and waits until the hook thread is ready to be stopped, so a shutdown racing
    /// startup still finds an id to post to.
    /// CONTRACT: polls `thread_id != 0 || handle.is_finished()` every 5 ms for at most 200
    /// iterations (~1 s), then returns the handle regardless; `main` calls `request_stop` then
    /// joins it (`src/main.rs`).
    pub(crate) fn spawn(
        &'static self,
        hook: WINDOWS_HOOK_ID,
        proc: HOOKPROC,
        what: &'static str,
    ) -> std::thread::JoinHandle<()> {
        let handle = std::thread::spawn(move || run(self, hook, proc, what));

        for _ in 0..200 {
            if self.thread_id.load(Ordering::SeqCst) != 0 || handle.is_finished() {
                break;
            }
            std::thread::sleep(Duration::from_millis(5));
        }

        handle
    }

    /// Asks the hook thread to end: sets `stop_requested` (read by `run` before its message
    /// loop), then posts `WM_QUIT` to `thread_id` when one is published, so `main` can join it.
    pub(crate) fn request_stop(&self) {
        // ORDER: flag first, then id load: a thread that has not published its id yet reads the
        // flag after publishing, and one that has is found here and posted its quit message.
        self.stop_requested.store(true, Ordering::SeqCst);
        let id = self.thread_id.load(Ordering::SeqCst);
        if id != 0 {
            unsafe {
                let _ = PostThreadMessageW(id, WM_QUIT, WPARAM(0), LPARAM(0));
            }
        }
    }
}

/// Install attempts before the thread gives up, and the backoff base.
/// UNIT: 5 attempts; sleep after failed attempt `n` (0-based) is 100 ms * (n + 1), none after the
/// last (100/200/300/400 ms).
/// WHY retry: a single failed `SetWindowsHookExW` used to end the thread after its id was
/// published, so `spawn`'s readiness wait could pass for a hook that was never installed.
const INSTALL_ATTEMPTS: u32 = 5;

fn run(thread: &'static HookThread, hook_id: WINDOWS_HOOK_ID, proc: HOOKPROC, what: &str) {
    unsafe {
        let module = GetModuleHandleW(None)
            .map(|handle| HINSTANCE(handle.0))
            .unwrap_or_default();
        let mut hook = None;
        for attempt in 0..INSTALL_ATTEMPTS {
            if thread.stop_requested.load(Ordering::SeqCst) {
                return;
            }
            match SetWindowsHookExW(hook_id, proc, module, 0) {
                Ok(installed) => {
                    hook = Some(installed);
                    break;
                }
                Err(error) => {
                    eprintln!("Failed to install the {what} hook: {error:?}");
                    if attempt + 1 < INSTALL_ATTEMPTS {
                        std::thread::sleep(Duration::from_millis(100 * u64::from(attempt + 1)));
                    }
                }
            }
        }
        let Some(hook) = hook else {
            return;
        };

        // ORDER: `PeekMessageW(..., PM_NOREMOVE)` forces the thread's message queue to exist
        // before the id is published; `PostThreadMessageW` fails on a thread that has no queue
        // yet, so a stop arriving between the id store and `GetMessageW` would otherwise have
        // nothing to post its quit message to.
        let mut queued = MSG::default();
        let _ = PeekMessageW(&mut queued, None, 0, 0, PM_NOREMOVE);

        // Published only once the hook is in: `spawn` waits on this id to call the thread ready
        // and `request_stop` posts to it, so a thread still retrying its install — or one that
        // has just given up — must not read as ready.
        thread
            .thread_id
            .store(GetCurrentThreadId(), Ordering::SeqCst);

        // A stop asked for while the install was being retried could not be posted to an id not
        // yet published; it is answered here, before the loop that would otherwise never end.
        if thread.stop_requested.load(Ordering::SeqCst) {
            let _ = UnhookWindowsHookEx(hook);
            thread.thread_id.store(0, Ordering::SeqCst);
            return;
        }

        // GOTCHA: `GetMessageW` returns -1 on error and `BOOL::as_bool` is `!= 0`, so an error
        // keeps this loop spinning; 0 (only `WM_QUIT`, posted by `request_stop`) ends it.
        let mut msg = MSG::default();
        while GetMessageW(&mut msg, None, 0, 0).as_bool() {}

        let _ = UnhookWindowsHookEx(hook);
        thread.thread_id.store(0, Ordering::SeqCst);
    }
}
