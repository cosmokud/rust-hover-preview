//! The listing's own selection and focus changes, witnessed by Windows instead of guessed
//! from the key that asked for them.
//!
//! **The keyboard hook counts a navigation key when it is pressed, before Explorer has moved
//! anything.** A held arrow key repeats, and a pinned tick that reads the selection between a
//! press and Explorer applying it answers the old file and spends the key's ticket — so the
//! file the key lands on is never read. This is the other, event-based witness: an
//! out-of-context `SetWinEventHook` on a thread of its own, turned into one run-wide ticket and
//! a wake of the Explorer hook. It fires once the shell has applied the change, so what the
//! woken tick reads is the landed selection.
//!
//! **Nothing is polled and nothing is timed**: the hook thread blocks in its message pump
//! between events, and a run with no pin following a listing pays one lock-free fact per event
//! and no lookups at all (see `listing_selection_changed`).

use super::*;
use windows::Win32::Foundation::WPARAM;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::Accessibility::{SetWinEventHook, UnhookWinEvent, HWINEVENTHOOK};
use windows::Win32::UI::WindowsAndMessaging::{
    DispatchMessageW, GetMessageW, PeekMessageW, PostThreadMessageW, TranslateMessage,
    EVENT_OBJECT_FOCUS, EVENT_OBJECT_SELECTIONREMOVE, MSG, PM_NOREMOVE, WINEVENT_OUTOFCONTEXT,
    WINEVENT_SKIPOWNPROCESS, WM_QUIT,
};

/// The out-of-context WinEvent hook that witnesses a listing's selection and focus changes, on
/// a message thread of its own.
///
/// Started with `run_explorer_hook` and dropped with it: `Drop` posts `WM_QUIT` to the thread's
/// queue and joins it, so the hook is unhooked and the thread never outlives the loop.
pub(super) struct SelectionEventWatch {
    thread_id: u32,
    thread: Option<std::thread::JoinHandle<()>>,
}

impl SelectionEventWatch {
    pub(super) fn start() -> Self {
        let (ready, installed) = std::sync::mpsc::channel::<u32>();
        let thread = std::thread::spawn(move || run_selection_event_hook(ready));
        // The thread publishes its id once the hook is installed and the queue exists, which is
        // what `Drop` posts its quit message to; a thread that could not install the hook drops
        // the sender and ends, leaving nothing to post to.
        let thread_id = installed.recv().unwrap_or(0);
        Self {
            thread_id,
            thread: Some(thread),
        }
    }
}

impl Drop for SelectionEventWatch {
    fn drop(&mut self) {
        if self.thread_id != 0 {
            // Safety: the thread is the watcher's own, and its message queue was made before the
            // id was published.
            unsafe {
                let _ = PostThreadMessageW(self.thread_id, WM_QUIT, WPARAM(0), LPARAM(0));
            }
        }
        if let Some(thread) = self.thread.take() {
            let _ = thread.join();
        }
    }
}

/// The watcher thread's whole body: install the hook, publish the thread's id, pump messages
/// until the quit arrives, and unhook.
fn run_selection_event_hook(ready: std::sync::mpsc::Sender<u32>) {
    // Safety: an out-of-context hook for the whole desktop's listings, with a callback that reads
    // atomics and the class of the window the event is about and nothing else.
    let hook = unsafe {
        SetWinEventHook(
            EVENT_OBJECT_FOCUS,
            EVENT_OBJECT_SELECTIONREMOVE,
            None,
            Some(listing_selection_changed),
            0,
            0,
            WINEVENT_OUTOFCONTEXT | WINEVENT_SKIPOWNPROCESS,
        )
    };
    if hook.0.is_null() {
        eprintln!("Failed to install the selection event hook");
        return;
    }

    // The thread's queue has to exist before its id is published: `PostThreadMessageW` to a
    // thread that has not made one fails, and that is the message that ends the loop below.
    let mut queued = MSG::default();
    // Safety: asks this thread's own queue to be made and peeks at nothing.
    let _ = unsafe { PeekMessageW(&mut queued, None, 0, 0, PM_NOREMOVE) };
    // Safety: asks for this thread's own id and reads nothing.
    let thread_id = unsafe { GetCurrentThreadId() };
    if ready.send(thread_id).is_err() {
        // Safety: unhooks the event hook this thread installed.
        unsafe {
            let _ = UnhookWinEvent(hook);
        }
        return;
    }

    let mut message = MSG::default();
    // Safety: pumps this thread's own queue, which is where out-of-context events are delivered;
    // `GetMessageW` blocks between them, so an idle run costs nothing.
    loop {
        // Zero is `WM_QUIT`, and -1 a failure that leaves the message empty: neither is a message
        // to dispatch, and both end the loop rather than spinning on a failed queue for ever.
        if unsafe { GetMessageW(&mut message, None, 0, 0) }.0 <= 0 {
            break;
        }
        // Safety: dispatches this thread's own message.
        unsafe {
            let _ = TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    // Safety: unhooks the event hook this thread installed before the thread ends.
    unsafe {
        let _ = UnhookWinEvent(hook);
    }
}

/// The WinEvent hook callback: one run-wide ticket and a wake when a listing reports a selection
/// or focus change after applying input.
///
/// **A run with no pin following a listing pays one atomic load per event and nothing else.**
/// The class and frame lookups below are syscalls, and they are made only while a pin that
/// follows the listing is up; a focus move in another program's chrome or in Explorer's own
/// toolbar and address bar is then refused without touching the woken loop.
unsafe extern "system" fn listing_selection_changed(
    _hook: HWINEVENTHOOK,
    event: u32,
    window: HWND,
    _object: i32,
    _child: i32,
    _thread: u32,
    _time: u32,
) {
    if !crate::app::seam::the_pin_follows_the_listing() {
        return;
    }
    if window.is_invalid() {
        return;
    }

    let mut class_name = [0u16; 256];
    // Safety: the class name is this window's and is written into this function's own buffer.
    let len = unsafe { GetClassNameW(window, &mut class_name) };
    if len <= 0 || !is_a_listing_selection_event(event, &class_name[..len as usize]) {
        return;
    }
    // The class names a control, not the program it belongs to: a `SysListView32` in another
    // program's window is not a listing this app answers for.
    if !crate::app::seam::a_listing_is_previewed(window) {
        return;
    }

    crate::app::seam::note_a_listing_selection_event();
    crate::app::seam::wake_tray();
}

/// Whether a WinEvent is a listing's own selection or focus change: an event in
/// `EVENT_OBJECT_FOCUS..=EVENT_OBJECT_SELECTIONREMOVE`, raised by a window whose class is one of
/// the shell's item hosts.
///
/// **`EVENT_OBJECT_SELECTIONWITHIN` is outside the range on purpose.** It reports a change within
/// a control that is not a different item picked, and the list's own scrolling can raise it; a
/// wheel notch is no witness to a pick (see `PinUpdateWatch::selection_witness`). The item hosts
/// are the windows the shell's rows are drawn in: Explorer's `DirectUIHWND` file view and the
/// `SHELLDLL_DefView` it stands under, and the `SysListView32` of Everything and Q-Dir's result
/// lists and any older list view. The frame's chrome — `ToolbarWindow32`, `Edit`, the address
/// band — is none of them, so a focus move there wakes nothing.
pub(super) fn is_a_listing_selection_event(event: u32, class_name: &[u16]) -> bool {
    if !(EVENT_OBJECT_FOCUS..=EVENT_OBJECT_SELECTIONREMOVE).contains(&event) {
        return false;
    }

    const ITEM_HOSTS: [&[u8]; 3] = [b"directuihwnd", b"syslistview32", b"shelldll_defview"];

    ITEM_HOSTS.iter().any(|host| {
        class_name.len() == host.len()
            && crate::shell::window_classes::starts_with_ascii_ignore_case(class_name, host)
    })
}
