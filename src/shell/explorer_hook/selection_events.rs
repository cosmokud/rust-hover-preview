//! Listing selection/focus changes witnessed by an out-of-context WinEvent hook instead of
//! guessed from the key press that asked for them.
//!
//! WHY: the keyboard hook counts a navigation key when pressed
//! (`src/shell/key_input.rs::note_a_keyboard_navigation_action`), before Explorer has moved
//! anything. A held arrow key repeats, and a pinned tick that reads the selection between the
//! press and Explorer applying it answers the old file and spends the key's ticket
//! (`PinUpdateWatch::selection_witness_due`), so the file the key lands on is never read. This
//! hook fires once the shell has applied the change: it bumps the run-wide ticket
//! (`src/app/seam.rs::note_a_listing_selection_event`) and wakes the hook loop
//! (`src/app/seam.rs::wake_tray`), so the woken tick reads the landed selection.
//!
//! INVARIANT: nothing is polled and nothing is timed — the hook thread blocks in `GetMessageW`
//! between events, and with no pin following a listing `listing_selection_changed` pays one
//! atomic load (`the_pin_follows_the_listing`) per event and no lookups at all.

use super::*;
use windows::Win32::Foundation::WPARAM;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::Accessibility::{SetWinEventHook, UnhookWinEvent, HWINEVENTHOOK};
use windows::Win32::UI::WindowsAndMessaging::{
    DispatchMessageW, GetMessageW, PeekMessageW, PostThreadMessageW, TranslateMessage,
    EVENT_OBJECT_FOCUS, EVENT_OBJECT_SELECTIONREMOVE, MSG, PM_NOREMOVE, WINEVENT_OUTOFCONTEXT,
    WINEVENT_SKIPOWNPROCESS, WM_QUIT,
};

/// Out-of-context WinEvent hook witnessing listing selection/focus changes, on a dedicated
/// message thread.
///
/// Lifetime: started in `run_explorer_hook` and dropped when it returns; `Drop` posts `WM_QUIT`
/// to the thread queue (only when a non-zero id was published) and joins, so the hook is
/// unhooked and the thread never outlives the loop.
pub(super) struct SelectionEventWatch {
    thread_id: u32,
    thread: Option<std::thread::JoinHandle<()>>,
}

impl SelectionEventWatch {
    pub(super) fn start() -> Self {
        let (ready, installed) = std::sync::mpsc::channel::<u32>();
        let thread = std::thread::spawn(move || run_selection_event_hook(ready));
        // The thread publishes its id only after the hook is installed and its message queue
        // exists; a thread that could not install the hook drops the sender and exits, leaving
        // `recv()` with `Err` -> id 0 -> `Drop` posts nothing and only joins.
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
            // SAFETY: `thread_id` is this watcher's own thread, and its message queue was made
            // before the id was published (`run_selection_event_hook`).
            unsafe {
                let _ = PostThreadMessageW(self.thread_id, WM_QUIT, WPARAM(0), LPARAM(0));
            }
        }
        if let Some(thread) = self.thread.take() {
            let _ = thread.join();
        }
    }
}

/// Watcher thread body: install the hook, publish the thread id, pump messages until quit,
/// unhook on exit.
fn run_selection_event_hook(ready: std::sync::mpsc::Sender<u32>) {
    // SAFETY: out-of-context hook over all processes/threads; `listing_selection_changed` reads
    // only atomics and class names.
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

    // ORDER: create this thread's message queue (`PeekMessageW(PM_NOREMOVE)`) before publishing
    // the thread id: `PostThreadMessageW` to a thread with no queue fails, and that is the
    // `WM_QUIT` that ends the loop below.
    let mut queued = MSG::default();
    // SAFETY: asks this thread's own queue to be created and peeks at nothing.
    let _ = unsafe { PeekMessageW(&mut queued, None, 0, 0, PM_NOREMOVE) };
    // SAFETY: reads only this thread's own id.
    let thread_id = unsafe { GetCurrentThreadId() };
    if ready.send(thread_id).is_err() {
        // SAFETY: unhooks the hook this thread installed.
        unsafe {
            let _ = UnhookWinEvent(hook);
        }
        return;
    }

    let mut message = MSG::default();
    // SAFETY: pumps this thread's own queue (where out-of-context events are delivered);
    // `GetMessageW` blocks between events, so an idle run costs nothing.
    loop {
        // 0 = `WM_QUIT`, -1 = failure with an empty message: neither is dispatched; both end the
        // loop rather than spinning on a failed queue forever.
        if unsafe { GetMessageW(&mut message, None, 0, 0) }.0 <= 0 {
            break;
        }
        // SAFETY: dispatches this thread's own message.
        unsafe {
            let _ = TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    // SAFETY: unhooks the hook this thread installed before the thread exits.
    unsafe {
        let _ = UnhookWinEvent(hook);
    }
}

/// WinEvent hook callback: bump the run-wide ticket and wake the hook loop when a listing
/// reports a selection/focus change after applying input.
///
/// INVARIANT: with no pin following a listing (`the_pin_follows_the_listing`) this returns after
/// one atomic load — the class/frame lookups below are syscalls made only while a pin following
/// the listing is up. Focus moves in another program's chrome or in Explorer's toolbar/address
/// bar are refused before touching the woken loop (`is_a_listing_selection_event`,
/// `a_listing_is_previewed`).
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
    // SAFETY: writes this window's class name into this function's own buffer.
    let len = unsafe { GetClassNameW(window, &mut class_name) };
    if len <= 0 || !is_a_listing_selection_event(event, &class_name[..len as usize]) {
        return;
    }
    // A class names a control, not its program: a `SysListView32` in another program's window is
    // not a listing this app answers for (`a_listing_is_previewed` asks the frame/window).
    if !crate::app::seam::a_listing_is_previewed(window) {
        return;
    }

    crate::app::seam::note_a_listing_selection_event();
    crate::app::seam::wake_tray();
}

/// Whether a WinEvent is a listing's own selection/focus change: `event` in
/// `EVENT_OBJECT_FOCUS..=EVENT_OBJECT_SELECTIONREMOVE` and `class_name` one of the shell's item
/// hosts.
///
/// WHY `EVENT_OBJECT_SELECTIONWITHIN` (0x8009) is outside the range: it reports a change within a
/// control, not a different item picked, and list scrolling can raise it; a wheel notch is not a
/// pick witness (`PinUpdateWatch::selection_witness`).
/// Hosts: Explorer's file view `DirectUIHWND` and the `SHELLDLL_DefView` above it, plus
/// `SysListView32` (Everything, Q-Dir panes, older list views). Frame chrome (`ToolbarWindow32`,
/// `Edit`, the address band) matches none, so focus there wakes nothing.
/// CONTRACT: class match is exact length + ASCII case-insensitive
/// (`starts_with_ascii_ignore_case`); no substring matching.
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
