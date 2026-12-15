//! The thread a low-level hook lives on, shared by the watchers that install one.
//!
//! The system calls a low-level hook procedure on the thread that installed it, so
//! that thread must keep dispatching messages for the life of the process. The
//! watchdog apps use has no other pump, and the message loop is the whole of what
//! the thread does once the hook is in.

use std::sync::atomic::{AtomicBool, AtomicU32, Ordering};
use std::time::Duration;
use windows::Win32::Foundation::{HINSTANCE, LPARAM, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::WindowsAndMessaging::{
    GetMessageW, PeekMessageW, PostThreadMessageW, SetWindowsHookExW, UnhookWindowsHookEx,
    HOOKPROC, MSG, PM_NOREMOVE, WINDOWS_HOOK_ID, WM_QUIT,
};

/// One hook thread's own two answers: the id of the thread that installs the hook, and whether a
/// stop was asked for before that id was known.
///
/// **A stop asked for while the install is still being retried is not lost.** The id is not
/// published until the hook is in, so `request_stop` has nothing to post to during the retry
/// window; the flag is what the thread reads once it has an id, before it enters the message
/// loop. Without it a shutdown landing in that window could leave the thread parked in
/// `GetMessageW` for ever while `main` waited to join it.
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

    /// Starts the hook thread and waits until it is ready to be stopped, so a shutdown
    /// racing with startup can still end it. `main` joins the returned handle after
    /// `request_stop`.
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

    /// Wakes the hook thread's message pump so `main` can join it.
    pub(crate) fn request_stop(&self) {
        // The flag goes first: a thread that has not published its id yet reads it after
        // publishing, and one that has reads the id below and is posted its quit message.
        self.stop_requested.store(true, Ordering::SeqCst);
        let id = self.thread_id.load(Ordering::SeqCst);
        if id != 0 {
            unsafe {
                let _ = PostThreadMessageW(id, WM_QUIT, WPARAM(0), LPARAM(0));
            }
        }
    }
}

/// How many times the install is attempted before the thread gives up, and the backoff between
/// attempts in milliseconds times the attempt number. A failed `SetWindowsHookExW` used to end the
/// thread on its first answer, with the thread id already published — so the readiness wait in
/// `spawn` could pass for a hook that was never installed, and nothing ever retried it.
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

        // **The message queue exists before the id is published.** `PostThreadMessageW` fails on
        // a thread that has not made one yet, so a stop arriving between the id being stored and
        // `GetMessageW` would otherwise have nothing to post its quit message to.
        let mut queued = MSG::default();
        let _ = PeekMessageW(&mut queued, None, 0, 0, PM_NOREMOVE);

        // Published only once the hook is in: `spawn` waits on this id to call the thread ready
        // (and `request_stop` posts to it), so a thread still retrying its install — or one that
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

        let mut msg = MSG::default();
        while GetMessageW(&mut msg, None, 0, 0).as_bool() {}

        let _ = UnhookWindowsHookEx(hook);
        thread.thread_id.store(0, Ordering::SeqCst);
    }
}
