//! System-wide mouse-wheel watcher.
//!
//! The Explorer hook resolves hovered files from the cursor position, so a wheel
//! scroll that moves the list under a parked pointer is invisible to it: nothing
//! changes until the mouse is moved. A low-level mouse hook reports wheel
//! messages without touching Explorer, and the hook thread publishes a monotonic
//! tick counter that the polling loop consumes to re-resolve the item under the
//! cursor once the list settles.
//!
//! That counter is the run's rather than this process's, because the loop that consumes it is the
//! tray's and the hook may be a viewer's (see `app::seam::WHEEL_TICKS`).
//!
//! The same hook is what lets a scrollable text preview take the wheel: a preview the
//! user has not pressed is a window the keyboard is not in, so Windows would deliver
//! its wheel messages to Explorer instead. When the pointer is inside the region a
//! scrollable preview published, the message is swallowed here and counted for the
//! preview thread.
//!
//! It is the same hook again for a pinned picture, whose window is one nobody is in
//! either: a notch over it is the picture being zoomed, and the count is left for the
//! window procedure to take (see `PIN_ZOOM_REGION`).
//!
//! And for a pinned page, where the notch is its own text size rather than its place:
//! a `Ctrl` held over one steps the size, and a page short enough to fit its box is
//! resized even though it has no scroll to give (see `TEXT_SIZE_REGION`).
//!
//! And it is the same hook that has to *stop* there, because a region is a box on the
//! screen and not a claim on what is in front of it: a pin can be behind another
//! program — that is what `Pin Mode → Always on Top` off means — and a notch turned
//! while the user is working in that program is that program's. So a notch belongs to
//! this app only while the preview is the surface the pointer is standing on, which is
//! the question the preview thread answers once a tick and publishes here: a pin raised
//! over the listing the user is working in is exactly that surface, with the keyboard
//! still in the listing behind it (see `publish_preview_under_the_pointer`), and a pin
//! behind another program is not (see `key_input::pin_owns_foreground`).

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

/// The keyboard ticket the mouse-move anchor below was last seeded for (see `note_a_pointer_move`).
static MOUSE_MOVE_ANCHOR_KB_TICKET: AtomicU64 = AtomicU64::new(u64::MAX);
/// The x coordinate the mouse-move anchor stands at, in screen pixels.
static MOUSE_MOVE_ANCHOR_X: AtomicI32 = AtomicI32::new(0);
/// The y coordinate the mouse-move anchor stands at, in screen pixels.
static MOUSE_MOVE_ANCHOR_Y: AtomicI32 = AtomicI32::new(0);

/// Thread running the hook's message pump, published so shutdown can wake it.
static WHEEL_THREAD: super::hook_thread::HookThread = super::hook_thread::HookThread::new();

/// Whether a notch inside a region this app published is this app's to take (see
/// `wheel_hook_proc`).
///
/// Two questions and either one is enough. The keyboard's is the older of the two: a pin that is
/// Always On Top, or one the user has clicked into, is a preview standing over the pointer wherever
/// the keyboard is, and a hover — no pin up — is a window nothing can be above. The pointer's is
/// the one that made a raised pin scrollable without a click: the preview is what the pointer is
/// standing on, which the preview thread read off the desktop once a tick (see
/// `the_pointer_is_on`).
///
/// **It is asked of the one block whose box the notch was turned in**, and of no other: a detached
/// window's box is its own, and the viewer that took its place in the ring is not the window the
/// pointer is standing on.
fn preview_takes_the_wheel(block: &'static crate::app::seam::ViewerFacts) -> bool {
    crate::shell::key_input::pin_owns_foreground(block)
        || crate::app::seam::the_pointer_is_on(block)
}

/// Number of wheel messages seen so far, counted across the whole desktop by whichever process of the
/// run holds this hook (see `app::seam::WHEEL_TICKS`).
pub fn wheel_tick_count() -> u64 {
    crate::app::seam::wheel_ticks_seen()
}

/// Whether the pointer at `point` is past the keyboard tolerance from `anchor`: the distance the
/// hover machinery ignores before the hand counts as the mouse's (20 logical pixels).
fn pointer_moved_past_the_keyboard_tolerance(anchor: (i32, i32), point: (i32, i32)) -> bool {
    let tolerance = KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS as i32;
    (point.0 - anchor.0).abs() > tolerance || (point.1 - anchor.1).abs() > tolerance
}

/// What one `WM_MOUSEMOVE` does to the mouse-move anchor, from whether the keyboard moved last and
/// how far the pointer is from the anchor.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum MouseMoveStep {
    /// The first move after a keyboard ticket: seed the anchor to the pointer and count nothing.
    SeedAnchor,
    /// Past the keyboard tolerance: count a mouse action and move the anchor here.
    NoteAction,
    /// Inside the tolerance: leave the anchor and the action tickets alone.
    Inside,
}

/// **A parked pointer is not a move just because Windows sent a `WM_MOUSEMOVE`.** After a keyboard
/// action the first move seeds the anchor to wherever the pointer is now, so a pre-keystroke
/// position is never what the movement is measured against; only a real move past the tolerance
/// counts as the mouse taking over (see `note_a_pointer_move`).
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

/// Note a `WM_MOUSEMOVE` against the anchor: seed it after a keyboard action, and count a mouse
/// action once the pointer has travelled past the keyboard tolerance. Pure atomics and no syscall.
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

/// Whether `Ctrl` is held, asked of the keyboard rather than read from the message: a wheel message
/// carries no modifiers of its own, and this is a read of one number where a low-level callback may
/// do nothing else (see `wheel_hook_proc`).
fn control_is_down() -> bool {
    unsafe { GetAsyncKeyState(VK_CONTROL.0 as i32) as u16 & 0x8000 != 0 }
}

/// Starts the hook thread; `main` joins the returned handle after `request_stop`.
pub fn spawn_wheel_watcher() -> std::thread::JoinHandle<()> {
    WHEEL_THREAD.spawn(WH_MOUSE_LL, Some(wheel_hook_proc), "mouse wheel")
}

/// Zero-alloc stack `[u16; 64]` class-name equality check for low-level hook callbacks.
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

/// Put the standing window of ours behind the window a press landed in, or ask for nothing.
///
/// **It is the press and not a foreground transition**, which is the difference that took three attempts
/// to find: a press inside the window that is already active — every press a listing is made of — moves
/// no foreground, so the road that watched the foreground never saw one, and the pin stayed over the
/// listing it was pressed in (see `lower_pinned_preview`, which carries the history).
///
/// Nothing here places a window. A placement is a call into the window manager and this callback runs
/// inside the OS input path, so the ask is published and the preview loop makes it on its own tick: the
/// same road a pick's press takes (see `ask_the_pin_to_go_behind`).
///
/// **A press the pick road is going to answer is no press of this one.** The press that lands in the
/// listing behind a pin that follows that listing is the press of a pick: the file under it is read by
/// the hook's own tick and the pin is asked to show it, and asking the pin to go behind the listing
/// first is one press answered twice — the listing over the pin until the pick's raise lands, which is
/// the flash a mouse pick has and a keyboard pick does not (see `the_pick_road_answers` and
/// `a_press_puts_us_behind`). A press that names no file is still answered, and answered behind: the
/// hook's `pin_press_was_not_a_pick` is that press's own.
///
/// **Every process that draws a window of ours holds one of these hooks**, which is what makes the rule
/// the same for a detached window as for a pin: each asks about the press, and each answers with the
/// window it holds.
fn note_a_press(point: POINT) -> bool {
    // A press on a desktop with nothing of ours standing is no press of ours: one atomic, which is what
    // every press costs on a run with no pin up.
    if !a_window_of_ours_stands() {
        return false;
    }

    // Safety: asks the desktop for the window under a point it was given; dereferences nothing.
    //
    // **And it is the point's own window, not the desktop's hit test.** A tooltip standing over the
    // row it describes is named by that hit test and is nobody's listing — so a press on the *text* of
    // a row read through it puts the pin behind the tooltip's program (Everything's, whose rows are
    // the ones a tooltip is up on) and the pick that press made raises the pin again a tick later: the
    // listing flashing over the pin for the length of one click, which a press on the row's empty space
    // never showed because no tooltip stands there (see `the_window_under_the_point`).
    let window = crate::shell::window_classes::the_window_under_the_point(point);
    note_a_press_on(window, point)
}

/// The press road with the window the press landed in handed in: what [`note_a_press`] answers once
/// the desktop has named that window, so the rule can be tested with a window a test made rather than
/// one under the pointer on the desktop.
pub(crate) fn note_a_press_on(window: HWND, point: POINT) -> bool {
    let ours = press_is_inside_ours(window, point);
    // **A press that is not ours is the one thing a pin's search field is told about.** This callback
    // stands on every press on the desktop, and a pin takes no activation: a click on another window is
    // a caret the hand has let go of, and this counter is where the pin hears of it (see
    // `seam::note_a_press_elsewhere`). It is also what closes a pin under `Out of Focus → Close` that
    // never held the foreground (see `a_press_elsewhere_closes_the_pin`), so the loop is woken here
    // even where nothing is asked to go behind: the close lands on this press rather than after an
    // idle wait.
    if !ours {
        crate::app::seam::note_a_press_elsewhere();
        wake_preview_loop();
    } else if press_counts_elsewhere(window, point) {
        // A press inside the pin's box on another program that stands over the pin: the box
        // belongs to the pin only while the pin is in front of the window the hit test named (see
        // `press_counts_elsewhere`).
        crate::app::seam::note_a_press_elsewhere();
        wake_preview_loop();
    }
    let always_on_top = our_window_stands_over_everything();
    let the_listing_answers = !ours && the_pick_road_answers(window);

    if !a_press_puts_us_behind(true, ours, true, always_on_top, the_listing_answers) {
        return ours;
    }

    // The frame and not the window: a press inside a listing is a press on one of its children, and a
    // window put behind a child is a placement the desktop does nothing with (see `the_frame_of`).
    let behind = crate::shell::window_classes::the_frame_of(window);
    ask_the_pin_to_go_behind(behind.0 as isize);
    // The ask is an atomic and nothing else, so the loop that reads it is woken for it: the press is a
    // window being put over ours, and a lowering one tick late is the listing flashing over the pin.
    wake_preview_loop();
    ours
}

/// Whether a press at `point` lands on one of this app's own windows (or inside the standing pin's
/// box), asked without a lock: the mouse hook's half of the click event's `outside_ours` (see
/// `app::seam::note_a_click`).
fn a_press_lands_on_ours(point: POINT) -> bool {
    if !a_window_of_ours_stands() {
        return false;
    }
    let window = crate::shell::window_classes::the_window_under_the_point(point);
    press_is_inside_ours(window, point)
}

/// Whether the window in front is a supported listing, asked without a lock: the mouse hook's half
/// of a pin press's foreground snapshot (see `key_input::note_mouse_button`).
fn the_foreground_is_a_listing() -> bool {
    let foreground = unsafe { GetForegroundWindow() };
    !foreground.is_invalid() && crate::app::seam::a_listing_is_previewed(foreground)
}

/// Wakes the hook thread's message pump so `main` can join it.
pub fn request_stop() {
    WHEEL_THREAD.request_stop()
}

/// The hook's own procedure, `pub(crate)` so that a test can hand it a wheel message the way the
/// system does — three numbers and a struct — since what it decides is which of the three owners a
/// notch belongs to, and whether the loop that reads the count is woken for it.
pub(crate) unsafe extern "system" fn wheel_hook_proc(
    code: i32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // Keep this callback cheap: every mouse message on the desktop waits for it
    // to return, so it reads one rectangle without blocking and otherwise touches
    // a single atomic.
    //
    // **A window of its own publishes no run-level input event**: the serving viewer holds a
    // mouse hook of its own, and both hooks see every button and notch on the desktop — counting
    // them here as well would double the wheel ticks, the mouse-action tickets and the preview
    // toggle, and the two would race over the click point and its outside-ours answer. What a
    // window of its own still does is answer its own presses (see `note_a_press`).
    let detached = crate::app::detach::is_detached();
    // The pin key may be a mouse button, and a button never reaches the keyboard hook: its edge is
    // counted here instead, so a click shorter than the preview loop's wait is still a press. The
    // message is passed on like every other — the button is another window's as much as this app's.
    if code == HC_ACTION as i32 {
        // An edge of any kind wakes a backed-off Explorer hook (see `HOOK_IDLE_BACKED_OFF`),
        // clearing the flag here so only the first edge signals the event.
        crate::app::seam::wake_the_hook_if_idle_backed_off();
        match wparam.0 as u32 {
            // A pointer whose hand has moved past the keyboard tolerance is the mouse driving the
            // screen again, asked before any press so the cold-pin road sees the move even when no
            // button follows it. Pure atomics, no syscall and no wake.
            WM_MOUSEMOVE => {
                // Safety: the desktop passes the event's own `MSLLHOOKSTRUCT` in `lParam` of an
                // `HC_ACTION` call, and it outlives this callback.
                let info = unsafe { &*(lparam.0 as *const MSLLHOOKSTRUCT) };
                if !detached {
                    note_a_pointer_move(info.pt);
                }
                // And whether the pointer has come near a standing pin or left it, which is what
                // tells a loop that is sleeping between ticks to wake and ask the pin's chrome
                // again: the hook is the one thing of ours that sees the pointer while it is over
                // nobody of ours, and a hand arriving at the edge of a pin is just such a move
                // (see `note_the_pointer_near_a_pin`).
                crate::ui::preview_window::note_the_pointer_near_a_pin((info.pt.x, info.pt.y));
            }
            // A press, and not the pin key's button: the button a pin key names is a press that raises or
            // lowers the pin, and a demotion on it would be the key answering twice (see `note_a_press`).
            WM_LBUTTONDOWN | WM_RBUTTONDOWN => {
                // Safety: the desktop passes the event's own `MSLLHOOKSTRUCT` in `lParam` of a
                // `HC_ACTION` call, and it outlives this callback.
                let info = unsafe { &*(lparam.0 as *const MSLLHOOKSTRUCT) };
                // A press on one of our own preview/pin windows is the pin being used, not the
                // pointer taking the listing; any other press is the mouse driving the screen.
                let ours = note_a_press(info.pt);
                if !detached {
                    crate::app::seam::note_a_click((info.pt.x, info.pt.y), !ours);
                    if !ours {
                        crate::app::seam::note_a_mouse_action();
                    }
                }
            }
            WM_MBUTTONDOWN | WM_MBUTTONUP => {
                // Safety: the desktop passes the event's own `MSLLHOOKSTRUCT` in `lParam` of an
                // `HC_ACTION` call, and it outlives this callback.
                let info = unsafe { &*(lparam.0 as *const MSLLHOOKSTRUCT) };
                let down = wparam.0 == WM_MBUTTONDOWN as usize;
                let point = (info.pt.x, info.pt.y);
                let pin_key = down && crate::shell::key_input::a_mouse_button_is_the_pin_key(0x04);
                // **The pin key's own mouse button does not hand the screen to the mouse.**
                // Pressing mouse3 to pin a keyboard-selected file is still the keyboard taking
                // the screen, so only a middle press no pin chord binds counts as a mouse action.
                // It is also a pick click for the selection watch (see `note_a_click`).
                if down && !pin_key && !detached {
                    crate::app::seam::note_a_mouse_action();
                    crate::app::seam::note_a_click(point, !a_press_lands_on_ours(info.pt));
                }
                // VK_MBUTTON. The preview shortcut is global: a button bound to it is counted
                // here even in a document's window, and the toggle never swallows the button
                // (see `key_input::note_toggle_mouse_button`). A button no toggle chord names
                // costs the chord table one read.
                if !detached {
                    crate::shell::key_input::note_toggle_mouse_button(0x04, down);
                }
                // **A button pressed in a document is the document's.** Our chrome claims input only
                // on its own strips, so a middle click in Chromium's page turns nothing of ours —
                // nothing counted and no pin raised or lowered (see `a_documents_window`).
                // One atomic read when no document viewer is up: a middle click on an ordinary
                // desktop takes no window lookup at all.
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
                // The button id is the high word of mouseData, the same place a notch's delta
                // sits for the wheel: 1 is XBUTTON1 (mouse4), 2 is XBUTTON2 (mouse5).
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
                    // The same pin-key exception as the middle button: a button bound as the pin
                    // key raises or lowers the pin rather than handing the screen to the mouse.
                    if down && !pin_key && !detached {
                        crate::app::seam::note_a_mouse_action();
                    }
                    // Counted for the preview shortcut whatever window the pointer is in: the
                    // toggle is global and never swallowed, while the pin gate below is the one
                    // a document's window stands down.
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
        // A low-level hook carries the delta in the high word of `mouseData` — the
        // message's own `wParam` is not filled in here, which is why reading it there
        // would count every notch as zero. A horizontal wheel reports a delta here too
        // and is passed through rather than counted: nothing this app owns moves sideways.
        let info = &*(lparam.0 as *const MSLLHOOKSTRUCT);
        let notches = (info.mouseData >> 16) as u16 as i16 as i32;

        // A notch over any box this app published is claimed below. One atomic load gates
        // every block × region scan when no preview or pin has a wheel region up.
        if crate::app::seam::a_wheel_region_is_published() {
            // A notch over the volume popup or the button that opens it is the level's, and it is
            // asked before the two regions below: the button sits inside the pin's own box, which
            // the zoom road claims whole, and the popup can float over a page that scrolls.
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

            // **A notch over a picture's pace control is the pace's**, and the picture's own zoom is what
            // it would otherwise be: `PIN_ZOOM_REGION` is published over the whole pin, panel and all,
            // so the two regions overlap and the order asked here is the whole of the lockout (see
            // `PIN_FPS_REGION`).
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
                // The box the preview published is asked first, and what owns the wheel second: in that
                // order, so that the second — a few calls into Windows — is a cost neither every wheel
                // message on the desktop nor a notch that is outside every preview pays (see
                // `preview_takes_the_wheel`).
                if preview_takes_the_wheel(block) {
                    // The wheel is the preview's, not Explorer's: count it for the
                    // preview thread and swallow the message so the list behind the
                    // preview does not move as well. `Ctrl` held makes it the page's own size rather
                    // than its place, which is the one grip a reader has on how large a pinned page is
                    // drawn (see `PIN_TEXT_SIZE_DELTA`).
                    //
                    // The loop that reads the count is woken for it, because the count is an atomic and
                    // nothing else: a notch turned while that loop is in its own wait for a pin would be
                    // read at the end of it — 62 ms, measured, which is four frames of a 144 Hz display
                    // and the whole of what makes a scroll start unevenly (see `wake_preview_loop`). Both
                    // counts are owed the same wake: a `Ctrl` notch is the page resized rather than moved,
                    // which waits on the same tick.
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

            // And the page's size for a page with no scroll to give: one that fits its box is a page
            // the branch above never reaches, because there is no scroll there for Explorer to lose —
            // so a `Ctrl` and a wheel over one is asked for here instead (see
            // `TEXT_SIZE_REGION`).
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

            // **A pinned model's notch is its own scene's**, and it is asked before the pictures' zoom below:
            // f3d's wheel is its camera's and not a picture of this app's, so the notch is posted to the
            // engine's window and swallowed here — the kinds a notch zooms are refused there rather than here
            // (see `pin_zoom_view`), and no notch falls through to the listing under the pin.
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

            // The playlist band under a pinned sound's card: a notch over it is the list being stepped
            // rather than the card being zoomed, and it is asked before the pictures' own notch because
            // a band stands inside the box that road claims whole (see `PIN_PLAYLIST_BAND`).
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

            // And the same answer for a pinned picture, which is a window the keyboard is not in for
            // the same reason: a hover the user pinned is a window nobody has pressed, so Explorer
            // would take the notch and scroll the list under it — and the whole of what a pin does not
            // get for free is the other half of that: a pin raised over the listing is still a window
            // the keyboard is not in, and it is the surface the pointer is on all the same (see
            // `preview_takes_the_wheel`). One that is behind another program is that program's.
            //
            // The loop that reads the count is woken here as well, because the count is an
            // atomic and nothing else: a notch turned while that loop is in its own wait for a
            // pin would be read at the end of it — 62 ms, measured, which is four frames of a
            // 144 Hz display and the whole of what makes a zoom start unevenly (see
            // `wake_preview_loop`).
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

        // **A pinned PDF scrolls itself.** A notch over a PDF viewer is Chromium's — the document
        // moves, `Ctrl` and a notch zoom it, and the listing behind it does not move at all — so it
        // is posted to the browser's own window under the point and counted by nothing this app
        // reads as a hover seam: a notch counted here as well would re-resolve the listing under a
        // pin the user is working in. It is asked last, after every region this app published,
        // because a viewer's band is a window rather than a box a pin published (see
        // `engines::pdf_viewer::the_window_under`, which is a class name rather than a table
        // because this callback may take no lock).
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
            // A notch Explorer took is the mouse driving the screen: it follows an arrow the list was
            // scrolled with, and the cold-pin road must read the row under the parked pointer, not the
            // focused item the keyboard left.
            crate::app::seam::note_a_mouse_action();
        }
    }

    CallNextHookEx(None, code, wparam, lparam)
}

/// Apply a `Ctrl`+wheel text-size notch and wake the preview loop when non-zero.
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

    /// **A detached window's mouse hook publishes no run-level input event.** Every viewer holds a
    /// mouse hook of its own, so a detached window counting a click, a mouse action or a notch
    /// beside the serving viewer would double the run's tickets and race the click's fields (see
    /// `app::seam::note_a_click`). Its own press road still runs (see `note_a_press`).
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

    /// **A pointer move counts as the mouse's only past the keyboard tolerance.** The boundary is
    /// the hover machinery's own 20 px: exactly 20 is still inside, 21 on either axis is past it.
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

    /// **The first mouse move after a keyboard ticket seeds the anchor instead of measuring against
    /// a pre-keystroke position**, and only a later move past the tolerance counts as the mouse
    /// taking the screen back.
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
