//! System-wide mouse-wheel watcher (`WH_MOUSE_LL`) and the run's wheel bookkeeping.
//!
//! WHY: the Explorer hook (`src/shell/explorer_hook/main_loop.rs`) resolves the hovered file from
//! cursor position, so a wheel scroll that moves the list under a parked pointer changes nothing
//! until the mouse moves. This hook sees wheel messages without touching Explorer and counts
//! unclaimed ones into `WHEEL_TICKS`; the Explorer hook loop compares `wheel_tick_count()` and
//! re-resolves the item under the pointer where the wheel moved it. Run-wide
//! (`app::seam::WHEEL_TICKS`) because the consuming loop is the tray's while the hook may belong to
//! a viewer process (`count_a_wheel_notch` / `wheel_ticks_seen`).
//!
//! The same hook claims the wheel for preview surfaces under the pointer, which an unpressed
//! preview/pin window would otherwise lose to Explorer (it is not the foreground window):
//! `TEXT_SCROLL_REGION` feeds `TEXT_SCROLL_DELTA`, or `PIN_TEXT_SIZE_DELTA` with `Ctrl`;
//! `TEXT_SIZE_REGION` handles a pinned page that fits its box (no scroll); `PIN_ZOOM_REGION` feeds
//! `PIN_ZOOM_DELTA` (`take_pin_zoom_delta`, drained by `src/ui/preview_window/event_loop.rs`), not
//! a window procedure; `PIN_VOLUME_REGION`, `PIN_FPS_REGION`, `MODELS_BAND`
//! (`post_a_notch_to_the_model`, drained by the preview loop and posted to the f3d engine) and
//! `PIN_PLAYLIST_BAND` claim their bands before the zoom region that covers the whole pin box.
//!
//! GOTCHA: a published region is a screen box, not proof the app is in front. A pin behind another
//! program (`Pin Mode → Always on Top` off) must leave that program's wheel alone. Every claim is
//! gated by `preview_takes_the_wheel`: the keyboard rule (`pin_owns_foreground`: no pin up, topmost
//! pin, or pin/video window foreground) or the pointer rule (`the_pointer_is_on`, from
//! `PREVIEW_UNDER_POINTER`, published once a tick by `publish_current_preview_hover`). The pointer
//! rule is what lets a non-topmost pin raised over the listing scroll while focus stays in it.

use crate::app::seam::{
    ask_the_pin_to_go_behind, MODELS_BAND, PIN_FPS_DELTA, PIN_FPS_REGION, PIN_PLAYLIST_BAND,
    PIN_PLAYLIST_DELTA, PIN_TEXT_SIZE_DELTA, PIN_VOLUME_DELTA, PIN_VOLUME_REGION, PIN_ZOOM_DELTA,
    PIN_ZOOM_REGION, TEXT_SCROLL_DELTA, TEXT_SCROLL_REGION, TEXT_SIZE_REGION,
};
use crate::app::seam::{post_a_notch_to_the_model, wake_preview_loop};
use crate::engines::pdf_viewer::{a_documents_window, any_viewer_is_up};
use crate::shell::explorer_hook::{
    a_press_puts_us_behind, a_window_of_ours_stands, our_window_stands_over_everything,
    press_counts_elsewhere, press_is_inside_ours, the_pick_road_answers,
    KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS,
};
use std::sync::atomic::{AtomicI32, AtomicU64, Ordering};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, WPARAM};
use windows::Win32::UI::Input::KeyboardAndMouse::{GetAsyncKeyState, VK_CONTROL};
use windows::Win32::UI::WindowsAndMessaging::{
    CallNextHookEx, GetForegroundWindow, WindowFromPoint, HC_ACTION, MSLLHOOKSTRUCT, WH_MOUSE_LL,
    WM_LBUTTONDOWN, WM_MBUTTONDOWN, WM_MBUTTONUP, WM_MOUSEHWHEEL, WM_MOUSEMOVE, WM_MOUSEWHEEL,
    WM_RBUTTONDOWN, WM_XBUTTONDOWN, WM_XBUTTONUP,
};

/// `last_keyboard_action()` ticket the mouse-move anchor was last seeded for; `u64::MAX` =
/// never seeded (see `note_a_pointer_move`).
static MOUSE_MOVE_ANCHOR_KB_TICKET: AtomicU64 = AtomicU64::new(u64::MAX);
/// Anchor x (screen pixels from `MSLLHOOKSTRUCT.pt`) the mouse-move tolerance is measured
/// against.
static MOUSE_MOVE_ANCHOR_X: AtomicI32 = AtomicI32::new(0);
/// Anchor y (screen pixels from `MSLLHOOKSTRUCT.pt`) the mouse-move tolerance is measured
/// against.
static MOUSE_MOVE_ANCHOR_Y: AtomicI32 = AtomicI32::new(0);

/// The `WH_MOUSE_LL` hook thread (`src/shell/hook_thread.rs::HookThread`); `spawn_wheel_watcher`
/// installs on it, `request_stop` posts `WM_QUIT`, `main` joins it.
static WHEEL_THREAD: super::hook_thread::HookThread = super::hook_thread::HookThread::new();

/// Whether a notch inside a region this app published is the app's to take (`wheel_hook_proc`).
///
/// True when either rule answers for `block` (the block whose published box held the notch): the
/// keyboard's — `pin_owns_foreground(block)` (`src/shell/key_input.rs`): true when no pin is up
/// (`owner == 0`, a hover), the pin is `Pin Mode → Always on Top`, or the pin/video window is the
/// foreground window; or the pointer's — `the_pointer_is_on(block)` (`src/app/seam.rs`):
/// `PREVIEW_UNDER_POINTER` in `block` says the pointer stands on that block's preview surface
/// (published once a tick by `publish_current_preview_hover`). The pointer rule is what made a
/// raised non-topmost pin scrollable without a click while the keyboard stays in the listing.
///
/// WHY per block: each block publishes its own boxes and pointer answer; a detached window's answer
/// is its own, and the viewer that took over the ring is not the surface the pointer stands on.
fn preview_takes_the_wheel(block: &'static crate::app::seam::ViewerFacts) -> bool {
    crate::shell::key_input::pin_owns_foreground(block)
        || crate::app::seam::the_pointer_is_on(block)
}

/// Run-wide count of wheel messages that fell through `wheel_hook_proc` unclaimed (see
/// `app::seam::WHEEL_TICKS`): vertical and horizontal notches not claimed by a published region
/// and not posted to a model engine or document viewer, counted by the process holding the hook
/// (a detached window's hook counts none). Read by the Explorer hook loop
/// (`src/shell/explorer_hook/main_loop.rs`) to re-resolve the pointer target after a scroll.
pub fn wheel_tick_count() -> u64 {
    crate::app::seam::wheel_ticks_seen()
}

/// Whether `point` is strictly more than the keyboard tolerance from `anchor` on x or y.
/// UNIT: raw screen pixels (`MSLLHOOKSTRUCT.pt`) compared unscaled against
/// `KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS` (20.0 logical px in
/// `src/shell/explorer_hook/view_sort.rs`); unlike
/// `src/shell/explorer_hook/resolver.rs::KeyboardPointerPause::move_threshold_px` the constant is
/// not DPI-scaled here. Exactly at tolerance is inside (`>` per axis).
fn pointer_moved_past_the_keyboard_tolerance(anchor: (i32, i32), point: (i32, i32)) -> bool {
    let tolerance = KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS as i32;
    (point.0 - anchor.0).abs() > tolerance || (point.1 - anchor.1).abs() > tolerance
}

/// What one `WM_MOUSEMOVE` does to the mouse-move anchor: seed after a new keyboard ticket, count a
/// mouse action past the tolerance, or leave the anchor alone.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum MouseMoveStep {
    /// First move with the keyboard last action for a new keyboard ticket: set anchor = pointer,
    /// count nothing.
    SeedAnchor,
    /// Strictly past the tolerance: set anchor = pointer, then `note_a_mouse_action`.
    NoteAction,
    /// Within tolerance: anchor and action tickets untouched.
    Inside,
}

/// Pure step rule for `note_a_pointer_move`.
/// ORDER: `keyboard_last && anchor_keyboard_ticket != keyboard_ticket` -> `SeedAnchor` is checked
/// before distance. WHY: after a keyboard action the first `WM_MOUSEMOVE` (even parked-pointer
/// jitter) must seed the anchor, never measure against a pre-keystroke position; only a later move
/// strictly past the tolerance counts as the mouse taking the screen back.
fn the_mouse_move_step(
    keyboard_last: bool,
    anchor_keyboard_ticket: u64,
    keyboard_ticket: u64,
    anchor: (i32, i32),
    point: (i32, i32),
) -> MouseMoveStep {
    if keyboard_last && anchor_keyboard_ticket != keyboard_ticket {
        return MouseMoveStep::SeedAnchor;
    }
    if pointer_moved_past_the_keyboard_tolerance(anchor, point) {
        MouseMoveStep::NoteAction
    } else {
        MouseMoveStep::Inside
    }
}

/// Note a `WM_MOUSEMOVE` against the move anchor: `SeedAnchor` after a new keyboard action, else
/// one `note_a_mouse_action` past the tolerance (`the_mouse_move_step`).
/// GOTCHA: statics are atomics because a `WH_MOUSE_LL` callback may not lock; the OS calls the
/// hook on its installing thread only, so this callback never runs concurrently with itself.
fn note_a_pointer_move(point: POINT) {
    let keyboard = crate::app::seam::last_keyboard_action();
    let mouse = crate::app::seam::last_mouse_action();
    let keyboard_last = crate::app::seam::the_last_action_is_the_keyboard(keyboard, mouse);
    let anchor_keyboard_ticket = MOUSE_MOVE_ANCHOR_KB_TICKET.load(Ordering::Acquire);
    let anchor = (
        MOUSE_MOVE_ANCHOR_X.load(Ordering::Relaxed),
        MOUSE_MOVE_ANCHOR_Y.load(Ordering::Relaxed),
    );
    let point = (point.x, point.y);
    match the_mouse_move_step(
        keyboard_last,
        anchor_keyboard_ticket,
        keyboard,
        anchor,
        point,
    ) {
        MouseMoveStep::SeedAnchor => {
            MOUSE_MOVE_ANCHOR_X.store(point.0, Ordering::Relaxed);
            MOUSE_MOVE_ANCHOR_Y.store(point.1, Ordering::Relaxed);
            MOUSE_MOVE_ANCHOR_KB_TICKET.store(keyboard, Ordering::Release);
        }
        MouseMoveStep::NoteAction => {
            MOUSE_MOVE_ANCHOR_X.store(point.0, Ordering::Relaxed);
            MOUSE_MOVE_ANCHOR_Y.store(point.1, Ordering::Relaxed);
            crate::app::seam::note_a_mouse_action();
        }
        MouseMoveStep::Inside => {}
    }
}

/// Whether `Ctrl` is down: `GetAsyncKeyState(VK_CONTROL)` high bit `0x8000`.
/// WHY queried: a `WH_MOUSE_LL` callback gets `MSLLHOOKSTRUCT`, which carries no modifier state and
/// whose `wParam` is the message id (not the message's key-state word); one hook-safe call.
fn control_is_down() -> bool {
    unsafe { GetAsyncKeyState(VK_CONTROL.0 as i32) as u16 & 0x8000 != 0 }
}

/// Install the `WH_MOUSE_LL` hook on a new hook thread and return its join handle
/// (`src/shell/hook_thread.rs::HookThread::spawn`, waits up to ~1 s for the installed hook's thread
/// id).
/// Callers: `src/main.rs` (tray fallback in single-process mode; every viewer process). Shutdown:
/// `request_stop`, then join the handle.
pub fn spawn_wheel_watcher() -> std::thread::JoinHandle<()> {
    WHEEL_THREAD.spawn(WH_MOUSE_LL, Some(wheel_hook_proc), "mouse wheel")
}

/// Test-only reference for hook-safe class matching: zero-alloc stack copy (`[u16; 64]`), ASCII
/// case-insensitive equality, requires `raw_utf16.len() == expected.len()`.
/// GOTCHA: truncates `raw_utf16` at 64 code units before the length check, so a 64-byte `expected`
/// matches the first 64 units of a longer name. Production class checks live in
/// `src/shell/window_classes.rs::{starts_with_ascii_ignore_case, utf16_contains_ascii_ignore_case}`.
#[cfg(test)]
pub(crate) fn stack_class_matches_ascii_ignore_case(raw_utf16: &[u16], expected: &[u8]) -> bool {
    let mut buf = [0u16; 64];
    let len = raw_utf16.len().min(buf.len());
    buf[..len].copy_from_slice(&raw_utf16[..len]);
    len == expected.len()
        && buf[..len]
            .iter()
            .zip(expected)
            .all(|(ch, byte)| *ch < 0x80 && (*ch as u8).eq_ignore_ascii_case(byte))
}

/// Press-road entry for a left/right press at `point`: resolves the window under the point
/// (`src/shell/window_classes.rs::the_window_under_the_point`) and runs `note_a_press_on`.
/// Returns whether the press landed on ours.
///
/// CONTRACT: one atomic gate first (`a_window_of_ours_stands` = `PIN_KEYS_OWNER != 0`): with no
/// window of ours standing, a press costs one load and no desktop call.
fn note_a_press(point: POINT) -> bool {
    // Fast gate: nothing of ours standing (`a_window_of_ours_stands`: one Acquire load of
    // `PIN_KEYS_OWNER`) -> no press of ours, no desktop call.
    if !a_window_of_ours_stands() {
        return false;
    }

    // GOTCHA: use `the_window_under_the_point` (tooltip stripped), not raw `WindowFromPoint`: a
    // `tooltips_class32` popup over a row (Everything's, no owner) is what the raw hit test names
    // and is nobody's listing — read as it, a press on a row's text lowers the pin behind the
    // tooltip's program and the pick raises it again a tick later (one-click listing flash).
    let window = crate::shell::window_classes::the_window_under_the_point(point);
    note_a_press_on(window, point)
}

/// Press road once the desktop has named `window` under `point`: whether the press lands on ours
/// (`ours` = `press_is_inside_ours(window, point)`), the elsewhere press count, and the behind-ask
/// when the press lowers the standing window of ours. Returns `ours`.
///
/// CONTRACT: no window is placed here — a `WH_MOUSE_LL` callback runs inside the OS input path. The
/// lowering is published as the atomic `PIN_BEHIND_ASK` (`ask_the_pin_to_go_behind`, given
/// `the_frame_of(window)`: a placement behind a listing's child window is one the desktop ignores)
/// and executed by the preview loop (`take_the_pin_behind_ask` ->
/// `src/ui/preview_window/pin_lifecycle.rs::lower_pinned_preview`).
///
/// WHY the press, not a foreground transition: a press inside the already-active window (a
/// listing's rows/tree/toolbar) moves no foreground, so a foreground-driven rule never fired and
/// the pin stayed over the listing it was pressed in (history in `lower_pinned_preview`).
///
/// GOTCHA: a press the pick road answers is not lowered. With `PIN_FOLLOWS_THE_LISTING`, a press in
/// the followed listing behind the pin is a pick (`the_pick_road_answers`); lowering first would
/// answer one press twice and show the listing over the pin until the pick's raise lands
/// (`a_press_puts_us_behind`). A press naming no file is still lowered by the hook's
/// `pin_press_was_not_a_pick` (`src/ui/preview_window/requests.rs::pin_press_was_not_a_pick`).
///
/// INVARIANT: every process that draws a window of ours holds a mouse hook (tray fallback, serving
/// viewer, detached viewer), so each runs this road for the same press and answers with the window
/// its own block published (`PIN_KEYS_OWNER`).
///
/// Test seam: takes `window`/`point` directly so tests can drive it with a window they made
/// (`src/shell/explorer_hook/tests/presses.rs`) rather than the pointer's window on the desktop.
pub(crate) fn note_a_press_on(window: HWND, point: POINT) -> bool {
    let ours = press_is_inside_ours(window, point);
    // Presses elsewhere (`app::seam::note_a_press_elsewhere`): a pin takes no activation, so a
    // click on another window never arrives as a window message; readers compare the process-local
    // count once a tick to blur the playlist search field
    // (`src/ui/preview_window/pin_playlist.rs::the_tick_is_owed_a_repaint`) and to close a pin under
    // `Out of Focus → Close` that never held the foreground
    // (`src/ui/preview_window/pin_lifecycle.rs::a_press_elsewhere_closes_the_pin`). Wake the loop
    // so the close lands on this press, not after an idle wait.
    if !ours {
        crate::app::seam::note_a_press_elsewhere();
        wake_preview_loop();
    } else if press_counts_elsewhere(window, point) {
        // `ours` was true only through the pin's box: the window under the point is not ours and
        // the pin does not stand over it (`press_counts_elsewhere`), so this press counts elsewhere
        // too for `Out of Focus → Close`.
        crate::app::seam::note_a_press_elsewhere();
        wake_preview_loop();
    }
    let always_on_top = our_window_stands_over_everything();
    let the_listing_answers = !ours && the_pick_road_answers(window);

    if !a_press_puts_us_behind(true, ours, true, always_on_top, the_listing_answers) {
        return ours;
    }

    // The frame, not the window: `the_frame_of` walks to `GA_ROOT` because a placement behind a
    // listing's child window is one the desktop ignores.
    let behind = crate::shell::window_classes::the_frame_of(window);
    ask_the_pin_to_go_behind(behind.0 as isize);
    // The ask is an atomic store only, so wake the preview loop that drains it
    // (`take_the_pin_behind_ask`): a lowering one tick late is the listing flashing over the pin.
    wake_preview_loop();
    ours
}

/// Whether a middle press at `point` lands on ours (`press_is_inside_ours` on the tooltip-stripped
/// window under the point, which also covers the standing pin's box); `false` with nothing of ours
/// standing. Lock-free: supplies the `outside_ours` half of the middle-click
/// `app::seam::note_a_click`.
fn a_press_lands_on_ours(point: POINT) -> bool {
    if !a_window_of_ours_stands() {
        return false;
    }
    let window = crate::shell::window_classes::the_window_under_the_point(point);
    press_is_inside_ours(window, point)
}

/// Whether `GetForegroundWindow()` is a supported listing (`app::seam::a_listing_is_previewed`);
/// lock-free. Supplies `foreground_is_listing` (`explorer_fg`) for the mouse pin press snapshot
/// (`src/shell/key_input.rs::note_mouse_button` -> `note_a_pin_press_at`).
fn the_foreground_is_a_listing() -> bool {
    let foreground = unsafe { GetForegroundWindow() };
    !foreground.is_invalid() && crate::app::seam::a_listing_is_previewed(foreground)
}

/// Stop the hook thread (`src/shell/hook_thread.rs::HookThread::request_stop`): set
/// `stop_requested` and post `WM_QUIT` to its pump once the thread id is published, so `main` can
/// join the handle from `spawn_wheel_watcher`.
pub fn request_stop() {
    WHEEL_THREAD.request_stop()
}

/// `WH_MOUSE_LL` hook procedure: claims pointer-button edges for the pin key / preview toggle and
/// wheel notches for published regions, model engines and document viewers (or counts an unclaimed
/// notch for the run), then chains `CallNextHookEx`.
///
/// # Safety
///
/// Real hook arguments: `code == HC_ACTION` implies `lparam` is a live `MSLLHOOKSTRUCT` for the
/// duration of the call (never stored or returned); any other `code` only passes through to
/// `CallNextHookEx` and is never dereferenced.
///
/// `pub(crate)` so tests can hand it messages the way the system does (`HC_ACTION`, message id in
/// `wparam`, `MSLLHOOKSTRUCT` pointer in `lparam`): `src/ui/preview_window/tests/pin_fps.rs`,
/// `pin_volume.rs`, `pin_zoom.rs` and this module's tests.
pub(crate) unsafe extern "system" fn wheel_hook_proc(
    code: i32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // GOTCHA: a `WH_MOUSE_LL` callback blocks every mouse message on the desktop until it returns
    // (`LowLevelHooksTimeout` drops slow hooks): lock-free, allocation-free, no blocking window
    // manager call. Region scans are atomics plus lock-free Win32 queries (`WindowFromPoint`,
    // `GetClassNameW`, `GetForegroundWindow`); placement is posted to the preview loop
    // (`ask_the_pin_to_go_behind`), never done here.
    //
    // INVARIANT: a detached window's hook publishes no run-level input event: the serving viewer's
    // hook sees the same desktop-wide events, so counting here too would double `WHEEL_TICKS`,
    // mouse-action tickets and the preview toggle, and race `note_a_click`'s point/outside-ours
    // fields. A detached window still answers its own presses (`note_a_press`).
    let detached = crate::app::detach::is_detached();
    // The pin key and preview shortcut may bind mouse buttons (`mouse3`..`mouse5`,
    // `src/shell/key_binding.rs::parse_key`); buttons never reach `WH_KEYBOARD_LL`, so these edges
    // are counted here (`src/shell/key_input.rs::{note_mouse_button, note_toggle_mouse_button}`).
    // The message is always passed on: the button belongs to other windows too.
    if code == HC_ACTION as i32 {
        // Any `HC_ACTION` mouse message wakes a backed-off Explorer hook:
        // `wake_the_hook_if_idle_backed_off` clears `HOOK_IDLE_BACKED_OFF` and signals only on the
        // swap that cleared it (active path: one load).
        crate::app::seam::wake_the_hook_if_idle_backed_off();
        match wparam.0 as u32 {
            // `WM_MOUSEMOVE`: seed the move anchor after a keyboard action, or count the mouse
            // taking over past the tolerance (`note_a_pointer_move`: atomics only, no wake). Asked
            // before any press so the cold-pin road sees the move even with no button following
            // (`app::seam::note_a_mouse_action`); skipped for a detached window.
            WM_MOUSEMOVE => {
                // SAFETY: under `HC_ACTION`, `lParam` is a live `MSLLHOOKSTRUCT` (fn contract);
                // read only here, never escapes.
                let info = unsafe { &*(lparam.0 as *const MSLLHOOKSTRUCT) };
                if !detached {
                    note_a_pointer_move(info.pt);
                }
                // Also note whether the pointer entered/left the band near the standing pin's
                // edge, waking a sleeping preview loop so chrome is asked again
                // (`src/ui/preview_window/pin_chrome_layout.rs::note_the_pointer_near_a_pin`): the
                // hook sees the pointer while it is over nobody of ours. Runs for detached windows
                // too.
                crate::ui::preview_window::note_the_pointer_near_a_pin((info.pt.x, info.pt.y));
            }
            // Left/right press: never a pin-key button (`mouse3`..`mouse5` only), so it always runs
            // the press road (`note_a_press`).
            WM_LBUTTONDOWN | WM_RBUTTONDOWN => {
                // SAFETY: under `HC_ACTION`, `lParam` is a live `MSLLHOOKSTRUCT` (fn contract);
                // read only here, never escapes.
                let info = unsafe { &*(lparam.0 as *const MSLLHOOKSTRUCT) };
                // `ours` true = press on this app's window/pin box (pin being used, not a pick in
                // the listing): recorded as `note_a_click(point, outside_ours = !ours)`; a press
                // elsewhere also counts as a mouse action.
                let ours = note_a_press(info.pt);
                if !detached {
                    crate::app::seam::note_a_click((info.pt.x, info.pt.y), !ours);
                    if !ours {
                        crate::app::seam::note_a_mouse_action();
                    }
                }
            }
            WM_MBUTTONDOWN | WM_MBUTTONUP => {
                // SAFETY: under `HC_ACTION`, `lParam` is a live `MSLLHOOKSTRUCT` (fn contract);
                // read only here, never escapes.
                let info = unsafe { &*(lparam.0 as *const MSLLHOOKSTRUCT) };
                let down = wparam.0 == WM_MBUTTONDOWN as usize;
                let point = (info.pt.x, info.pt.y);
                let pin_key = down && crate::shell::key_input::a_mouse_button_is_the_pin_key(0x04);
                // Middle button (0x04 = VK_MBUTTON): a down edge bound as the pin key is the pin
                // action and must not count as a mouse action; a down edge no pin chord binds counts
                // a mouse action and a pick click (`note_a_click`) for the selection watch. An up
                // edge does neither.
                if down && !pin_key && !detached {
                    crate::app::seam::note_a_mouse_action();
                    crate::app::seam::note_a_click(point, !a_press_lands_on_ours(info.pt));
                }
                // Preview shortcut toggle (`src/shell/key_input.rs::note_toggle_mouse_button`):
                // global, counted for every middle/extra edge even in a document window (skipped
                // when detached). An unbound button costs one pass over `TOGGLE_CHORDS`
                // (`note_toggle_edge`).
                if !detached {
                    crate::shell::key_input::note_toggle_mouse_button(0x04, down);
                }
                // A press in a document viewer's window is the document's: the pin-key press road
                // (`key_input::note_mouse_button`) stands down there (the global toggle above still
                // counted). `any_viewer_is_up()` is one atomic; with no viewer up no window lookup
                // happens (`a_documents_window`, `src/engines/pdf_viewer.rs`).
                if !any_viewer_is_up() || !a_documents_window(unsafe { WindowFromPoint(info.pt) }) {
                    let foreground_is_listing = down && pin_key && the_foreground_is_a_listing();
                    crate::shell::key_input::note_mouse_button(
                        0x04,
                        down,
                        point,
                        foreground_is_listing,
                    );
                }
            }
            WM_XBUTTONDOWN | WM_XBUTTONUP => {
                // UNIT: XBUTTON id = high word of `mouseData` (same word a wheel delta uses):
                // 1 = XBUTTON1 (`mouse4`, VK 0x05), 2 = XBUTTON2 (`mouse5`, VK 0x06); others
                // ignored.
                let info = &*(lparam.0 as *const MSLLHOOKSTRUCT);
                let vk = match (info.mouseData >> 16) as u16 {
                    1 => 0x05, // VK_XBUTTON1
                    2 => 0x06, // VK_XBUTTON2
                    _ => 0,
                };
                if vk != 0 {
                    let down = wparam.0 == WM_XBUTTONDOWN as usize;
                    let pin_key =
                        down && crate::shell::key_input::a_mouse_button_is_the_pin_key(vk);
                    // Same pin-key exception as the middle button: a down edge not bound as the
                    // pin key counts a mouse action (extra buttons call no `note_a_click`; the
                    // middle button does).
                    if down && !pin_key && !detached {
                        crate::app::seam::note_a_mouse_action();
                    }
                    // Preview shortcut toggle: global, counted even in a document window (skipped
                    // when detached); the pin-key press gate below is the one that stands down in a
                    // document viewer.
                    if !detached {
                        crate::shell::key_input::note_toggle_mouse_button(vk, down);
                    }
                    if !any_viewer_is_up()
                        || !a_documents_window(unsafe { WindowFromPoint(info.pt) })
                    {
                        let foreground_is_listing =
                            down && pin_key && the_foreground_is_a_listing();
                        crate::shell::key_input::note_mouse_button(
                            vk,
                            down,
                            (info.pt.x, info.pt.y),
                            foreground_is_listing,
                        );
                    }
                }
            }
            _ => {}
        }
    }

    if code == HC_ACTION as i32
        && (wparam.0 == WM_MOUSEWHEEL as usize || wparam.0 == WM_MOUSEHWHEEL as usize)
    {
        // UNIT: wheel delta = high word of `MSLLHOOKSTRUCT.mouseData` as signed `i16` (120 = one
        // notch); the hook's `wparam` is the message id, not the message's key-state word, so
        // reading it there would give 0. `WM_MOUSEHWHEEL` carries its horizontal delta in the same
        // word. Only vertical notches are counted by the delta regions; `TEXT_SCROLL_REGION`,
        // `PIN_PLAYLIST_BAND` and `PIN_ZOOM_REGION` still swallow a horizontal message once
        // `preview_takes_the_wheel` holds (no count), the document-viewer branch posts it, and
        // unclaimed horizontal notches reach the count below.
        let info = &*(lparam.0 as *const MSLLHOOKSTRUCT);
        let notches = (info.mouseData >> 16) as u16 as i16 as i32;

        // One atomic load (`a_wheel_region_is_published`) gates every block/region scan below;
        // with no wheel region published none of the claimed-region arms runs.
        if crate::app::seam::a_wheel_region_is_published() {
            // Volume region first (`PIN_VOLUME_REGION`: open popup panel + its button, or the button
            // alone): the button lies inside the pin box `PIN_ZOOM_REGION` claims whole and the
            // panel can float over a scrollable page, so this order keeps those regions off the
            // notch. Vertical non-zero notches only.
            if wparam.0 == WM_MOUSEWHEEL as usize && notches != 0 {
                if let Some(block) = PIN_VOLUME_REGION.the_block_over((info.pt.x, info.pt.y)) {
                    if preview_takes_the_wheel(block) {
                        PIN_VOLUME_DELTA
                            .in_block(block)
                            .fetch_add(notches, Ordering::AcqRel);
                        wake_preview_loop();
                        return LRESULT(1);
                    }
                }
            }

            // Pace (FPS) region before zoom (`PIN_FPS_REGION`; ORDER is the whole lockout): its
            // panel sits inside the pin box `PIN_ZOOM_REGION` claims whole, so a pace notch is never
            // also a zoom. Vertical non-zero notches only.
            if wparam.0 == WM_MOUSEWHEEL as usize && notches != 0 {
                if let Some(block) = PIN_FPS_REGION.the_block_over((info.pt.x, info.pt.y)) {
                    if preview_takes_the_wheel(block) {
                        PIN_FPS_DELTA
                            .in_block(block)
                            .fetch_add(notches, Ordering::AcqRel);
                        wake_preview_loop();
                        return LRESULT(1);
                    }
                }
            }

            if let Some(block) = TEXT_SCROLL_REGION.the_block_over((info.pt.x, info.pt.y)) {
                // ORDER: published box first (`the_block_over`, atomics), ownership second
                // (`preview_takes_the_wheel`, may call `GetForegroundWindow` when a pin is up and
                // not topmost): a message outside every published box skips the ownership calls.
                if preview_takes_the_wheel(block) {
                    // The wheel belongs to the preview, not Explorer: add the delta to
                    // `TEXT_SCROLL_DELTA`, or to `PIN_TEXT_SIZE_DELTA` when `Ctrl` is down, and
                    // swallow the message (`LRESULT(1)`) so the listing behind does not move too.
                    // Both counts are drained on the preview loop's tick and owed the same wake:
                    // the count is only an atomic, and a loop waiting for a pin would otherwise
                    // read it at the end of its wait (62 ms measured: `STATIC_PIN_WAIT_MS` = 50 ms
                    // in `src/ui/preview_window/tick.rs`, rounded up to the 15.6 ms system timer
                    // tick; uneven scroll start; see `wake_preview_loop`). NOTE: horizontal messages
                    // and zero-delta vertical notches reaching this arm are swallowed without a
                    // count.
                    if wparam.0 == WM_MOUSEWHEEL as usize {
                        if control_is_down() {
                            PIN_TEXT_SIZE_DELTA
                                .in_block(block)
                                .fetch_add(notches, Ordering::AcqRel);
                        } else {
                            TEXT_SCROLL_DELTA
                                .in_block(block)
                                .fetch_add(notches, Ordering::AcqRel);
                        }
                        if notches != 0 {
                            wake_preview_loop();
                        }
                    }
                    return LRESULT(1);
                }
            }

            // Pinned page that fits its box (no scroll): `TEXT_SCROLL_REGION` is not published for
            // it, so `Ctrl`+wheel reaches this branch (`TEXT_SIZE_REGION`, `holding && pinned`) and
            // feeds the same `PIN_TEXT_SIZE_DELTA` through `apply_text_size_notch` (wakes only when
            // non-zero; the message is swallowed even at zero delta).
            if wparam.0 == WM_MOUSEWHEEL as usize && control_is_down() {
                if let Some(block) = TEXT_SIZE_REGION.the_block_over((info.pt.x, info.pt.y)) {
                    if preview_takes_the_wheel(block) {
                        apply_text_size_notch(
                            PIN_TEXT_SIZE_DELTA.in_block(block),
                            notches,
                            wake_preview_loop,
                        );
                        return LRESULT(1);
                    }
                }
            }

            // Model band before the pictures' zoom (`MODELS_BAND`): f3d's wheel is its camera's, and
            // a model has no `PinZoom` (`pin_zoom_view` has no view for it). A vertical non-zero
            // notch is counted for the preview loop (`post_a_notch_to_the_model`); the loop drains
            // it and posts `WM_MOUSEWHEEL` into the engine window with the point clamped to its
            // client (`src/ui/preview_window/f3d_player.rs::post_a_notch_to_the_model`); swallowed
            // here so it never falls through to the listing. Zero-delta vertical notches also
            // swallowed; horizontal ones fall through.
            if wparam.0 == WM_MOUSEWHEEL as usize {
                if let Some(block) = MODELS_BAND.the_block_over((info.pt.x, info.pt.y)) {
                    if preview_takes_the_wheel(block) {
                        if notches != 0 {
                            post_a_notch_to_the_model(block, info.pt.x, info.pt.y, notches);
                        }
                        return LRESULT(1);
                    }
                }
            }

            // Pinned sound playlist band (`PIN_PLAYLIST_BAND`): asked before the pictures' zoom
            // because the band lies inside the pin box `PIN_ZOOM_REGION` claims whole. A vertical
            // non-zero notch counts `PIN_PLAYLIST_DELTA` (playlist rows stepped, not card zoom) and
            // wakes the preview loop; horizontal and zero-delta notches are swallowed without a
            // count.
            if let Some(block) = PIN_PLAYLIST_BAND.the_block_over((info.pt.x, info.pt.y)) {
                if preview_takes_the_wheel(block) {
                    if wparam.0 == WM_MOUSEWHEEL as usize && notches != 0 {
                        PIN_PLAYLIST_DELTA
                            .in_block(block)
                            .fetch_add(notches, Ordering::AcqRel);
                        wake_preview_loop();
                    }
                    return LRESULT(1);
                }
            }

            // Pinned picture/page zoom region (`PIN_ZOOM_REGION`, the whole pin window box): a pinned
            // preview is unfocused, so Explorer would take the notch and scroll the list under it.
            // `preview_takes_the_wheel` accepts a raised pin over the listing via the pointer rule
            // and refuses a pin behind another program (`pin_owns_foreground`). A vertical non-zero
            // notch counts `PIN_ZOOM_DELTA` and wakes the preview loop (same 62 ms wait as text
            // scroll; `wake_preview_loop`); horizontal and zero-delta notches are swallowed without
            // a count.
            if let Some(block) = PIN_ZOOM_REGION.the_block_over((info.pt.x, info.pt.y)) {
                if preview_takes_the_wheel(block) {
                    if wparam.0 == WM_MOUSEWHEEL as usize && notches != 0 {
                        PIN_ZOOM_DELTA
                            .in_block(block)
                            .fetch_add(notches, Ordering::AcqRel);
                        wake_preview_loop();
                    }
                    return LRESULT(1);
                }
            }
        }

        // Document/PDF viewer: a notch over a WebView2 viewer window is Chromium's (the document
        // scrolls or zooms; the listing behind stays put). Asked after every published region
        // because a viewer is found by window class, not a published box: `any_viewer_is_up()`
        // (atomic) then `src/engines/pdf_viewer.rs::the_window_under` (`WindowFromPoint` + root
        // class name, lock-free: the hook may not lock). Vertical or horizontal notches with
        // non-zero delta are posted to the child under the point (`post_a_notch`) and swallowed;
        // nothing is counted into `WHEEL_TICKS`, so the listing under the pin is not re-resolved.
        if (wparam.0 == WM_MOUSEWHEEL as usize || wparam.0 == WM_MOUSEHWHEEL as usize)
            && notches != 0
            && any_viewer_is_up()
        {
            if let Some(window) = crate::engines::pdf_viewer::the_window_under(info.pt) {
                crate::engines::pdf_viewer::post_a_notch(window, wparam.0 as u32, notches, info.pt);
                return LRESULT(1);
            }
        }

        if !detached {
            crate::app::seam::count_a_wheel_notch();
            // Unclaimed notch (passes through `CallNextHookEx` to Explorer or another app): count it
            // in `WHEEL_TICKS` and note a mouse action, because the wheel moved the list under a
            // parked pointer and the cold-pin road must read the row under the pointer, not the
            // focused item the keyboard left. Covers horizontal notches; skipped when detached.
            crate::app::seam::note_a_mouse_action();
        }
    }

    CallNextHookEx(None, code, wparam, lparam)
}

/// Apply a `Ctrl`+wheel text-size notch: `fetch_add(notches, AcqRel)` on `delta`, then `wake()`
/// iff `notches != 0` (a zero-delta notch must not wake the preview loop).
fn apply_text_size_notch(delta: &std::sync::atomic::AtomicI32, notches: i32, wake: impl FnOnce()) {
    delta.fetch_add(notches, Ordering::AcqRel);
    if notches != 0 {
        wake();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn stack_class_name_check_matches_without_heap_allocation() {
        let tooltips: Vec<u16> = "tooltips_class32".encode_utf16().collect();
        let upper: Vec<u16> = "CABINETWCLASS".encode_utf16().collect();
        let non_ascii: Vec<u16> = "tooltips_\u{00E9}".encode_utf16().collect();

        assert!(stack_class_matches_ascii_ignore_case(
            &tooltips,
            b"tooltips_class32"
        ));
        assert!(stack_class_matches_ascii_ignore_case(
            &upper,
            b"cabinetwclass"
        ));
        assert!(!stack_class_matches_ascii_ignore_case(
            &tooltips,
            b"tooltips_class3"
        ));
        assert!(!stack_class_matches_ascii_ignore_case(
            &non_ascii,
            b"tooltips_e"
        ));
    }

    #[test]
    fn text_size_region_notch_wakes_preview_loop_only_when_nonzero() {
        let delta = std::sync::atomic::AtomicI32::new(0);

        let mut woke = 0u32;
        apply_text_size_notch(&delta, 0, || woke += 1);
        assert_eq!(woke, 0, "zero-delta notch must not wake preview loop");

        apply_text_size_notch(&delta, 120, || woke += 1);
        assert_eq!(woke, 1, "non-zero text-size notch must wake preview loop");
        assert_eq!(delta.load(Ordering::Acquire), 120);
    }

    /// A detached window's hook counts no run-level click, mouse action or wheel tick (`is_detached`
    /// skips them: a second hook on the same desktop would double `CLICK_TICKET` /
    /// `LAST_MOUSE_ACTION` / `WHEEL_TICKS` and race `note_a_click`'s fields). After
    /// `forget_this_window_is_its_own` the same left press counts once; the press road itself still
    /// runs when detached (`note_a_press`).
    #[test]
    fn a_detached_windows_hook_publishes_no_run_level_input_events() {
        let _room = crate::ui::preview_window::tests::the_room_to_itself();
        let _input = crate::app::seam::THE_INPUT_FACTS
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        use std::sync::atomic::Ordering;
        use windows::Win32::UI::WindowsAndMessaging::{HC_ACTION, WM_LBUTTONDOWN, WM_MOUSEWHEEL};

        struct NotDetached;
        impl Drop for NotDetached {
            fn drop(&mut self) {
                crate::app::detach::forget_this_window_is_its_own();
            }
        }
        let _cleanup = NotDetached;

        let owner_before = crate::app::seam::PIN_KEYS_OWNER.load(Ordering::Acquire);
        crate::app::seam::PIN_KEYS_OWNER.store(0, Ordering::Release);

        let press = MSLLHOOKSTRUCT {
            pt: POINT { x: 40, y: 60 },
            mouseData: 0,
            flags: 0,
            time: 0,
            dwExtraInfo: 0,
        };
        let wheel = MSLLHOOKSTRUCT {
            pt: POINT { x: 40, y: 60 },
            mouseData: 120u32 << 16,
            flags: 0,
            time: 0,
            dwExtraInfo: 0,
        };

        crate::app::detach::this_window_is_its_own();
        let clicks = crate::app::seam::click_ticket();
        let actions = crate::app::seam::last_mouse_action();
        let ticks = crate::app::seam::wheel_ticks_seen();

        unsafe {
            wheel_hook_proc(
                HC_ACTION as i32,
                WPARAM(WM_LBUTTONDOWN as usize),
                LPARAM(&press as *const MSLLHOOKSTRUCT as isize),
            );
            wheel_hook_proc(
                HC_ACTION as i32,
                WPARAM(WM_MOUSEWHEEL as usize),
                LPARAM(&wheel as *const MSLLHOOKSTRUCT as isize),
            );
        }

        assert_eq!(
            crate::app::seam::click_ticket(),
            clicks,
            "a detached window's hook counts no run-level click"
        );
        assert_eq!(
            crate::app::seam::last_mouse_action(),
            actions,
            "nor a run-level mouse action"
        );
        assert_eq!(
            crate::app::seam::wheel_ticks_seen(),
            ticks,
            "nor a run-level wheel tick"
        );

        crate::app::detach::forget_this_window_is_its_own();

        let clicks = crate::app::seam::click_ticket();
        unsafe {
            wheel_hook_proc(
                HC_ACTION as i32,
                WPARAM(WM_LBUTTONDOWN as usize),
                LPARAM(&press as *const MSLLHOOKSTRUCT as isize),
            );
        }
        assert_eq!(
            crate::app::seam::click_ticket(),
            clicks + 1,
            "the run's own hook counts the press once"
        );

        crate::app::seam::PIN_KEYS_OWNER.store(owner_before, Ordering::Release);
    }

    /// `pointer_moved_past_the_keyboard_tolerance` boundary: exactly the tolerance (20 raw px from
    /// `KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS`) on both axes is inside; one more on either axis is
    /// past it.
    #[test]
    fn a_pointer_move_is_past_the_keyboard_tolerance_only_after_twenty_pixels() {
        let anchor = (100, 100);
        let tolerance = KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS as i32;

        assert!(!pointer_moved_past_the_keyboard_tolerance(anchor, anchor));
        assert!(!pointer_moved_past_the_keyboard_tolerance(
            anchor,
            (100 + tolerance, 100 - tolerance)
        ));
        assert!(pointer_moved_past_the_keyboard_tolerance(
            anchor,
            (100 + tolerance + 1, 100)
        ));
        assert!(pointer_moved_past_the_keyboard_tolerance(
            anchor,
            (100, 100 - tolerance - 1)
        ));
        assert!(!pointer_moved_past_the_keyboard_tolerance(
            anchor,
            (100 + tolerance, 100 + tolerance)
        ));
    }

    /// `the_mouse_move_step`: with `keyboard_last` and a new keyboard ticket, `SeedAnchor` wins
    /// whatever the distance; a seeded anchor is `Inside` within tolerance and `NoteAction` past it;
    /// with the mouse already last, distance alone decides (no seeding).
    #[test]
    fn the_first_mouse_move_after_a_keyboard_ticket_seeds_the_anchor() {
        let keyboard_ticket = 7;
        let stale_anchor = (10, 10);
        let parked_at = (500, 400);

        assert_eq!(
            the_mouse_move_step(
                true,
                keyboard_ticket - 1,
                keyboard_ticket,
                stale_anchor,
                parked_at
            ),
            MouseMoveStep::SeedAnchor,
            "the first move for a keyboard ticket seeds the anchor whatever the old distance"
        );
        assert_eq!(
            the_mouse_move_step(
                true,
                keyboard_ticket,
                keyboard_ticket,
                parked_at,
                (parked_at.0 + 5, parked_at.1 - 5)
            ),
            MouseMoveStep::Inside,
            "a seeded anchor ignores movement inside the tolerance"
        );
        assert_eq!(
            the_mouse_move_step(
                true,
                keyboard_ticket,
                keyboard_ticket,
                parked_at,
                (parked_at.0 + 21, parked_at.1)
            ),
            MouseMoveStep::NoteAction,
            "past the tolerance the move counts as a mouse action"
        );
        assert_eq!(
            the_mouse_move_step(
                false,
                0,
                keyboard_ticket,
                parked_at,
                (parked_at.0, parked_at.1 + 21)
            ),
            MouseMoveStep::NoteAction,
            "with the mouse already last, a move past the anchor counts without seeding"
        );
        assert_eq!(
            the_mouse_move_step(
                false,
                0,
                keyboard_ticket,
                parked_at,
                (parked_at.0 - 20, parked_at.1)
            ),
            MouseMoveStep::Inside,
            "and a move inside the tolerance counts nothing"
        );
    }
}
