//! Pin drag lifecycle: begin a drag (`begin_pin_drag`), carry it (`carry_pin_drag_with_the_hand`),
//! end it (`finish_pin_drag`), and settle a capture lost (`pin_capture_lost`).

use super::*;

// Button state crosses from the Explorer hook process through the seam (`src/app/seam.rs`):
// `src/shell/explorer_hook/input.rs::pinned_mouse_buttons` is the only reader of the mouse buttons
// and publishes via `publish_pin_media_press`; this process only reads the published facts.
use crate::app::seam::{PIN_MEDIA_LEFT_DOWN, PIN_MEDIA_LEFT_PRESSES};
use crate::ui::preview_window::pin_trace::note_pin_trace;

/// Whether a pinned-window drag (move, resize or pan) is in hand right now.
///
/// CONTRACT: true iff `pin.dragging.is_some()`. Callers: the `DISPLAY_RESET` re-layout gate in
/// `src/ui/preview_window/event_loop.rs::run_preview_window` (a pending re-layout waits while a hand
/// owns the box) and the capture-lost trace in `src/ui/preview_window/window_proc.rs`.
pub(super) fn pin_is_dragging() -> bool {
    pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.dragging.is_some()))
        .unwrap_or(false)
}

/// Whether the hand is panning the picture inside a pinned window rather than moving the window.
///
/// CONTRACT: true only for `PinDragAction::Pan` (begun by `pin_input::begin_pin_pan`). Asked by
/// `src/ui/preview_window/event_loop.rs::run_preview_window`: a pan keeps the frame cadence and
/// waits on `wait_for_the_compositor` like wheel travel, so frames follow display flushes rather
/// than pointer reports.
pub(super) fn pin_is_panning() -> bool {
    pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                pin.dragging
                    .is_some_and(|drag| matches!(drag.action, PinDragAction::Pan { .. }))
            })
        })
        .unwrap_or(false)
}

/// Whether the hand is resizing a pinned window by one of its edges.
///
/// Asked by the message pump in `src/ui/preview_window/event_loop.rs::run_preview_window`: a resize
/// step is a full band compose + window resize (`pin_geometry::apply_pin_drag`), so the pump
/// dispatches at most one `WM_MOUSEMOVE` per tick and breaks; otherwise a pointer reporting up to
/// 1000/s would starve the tick and freeze playback until release.
pub(super) fn pin_is_resizing() -> bool {
    pin_state()
        .and_then(|pinned| {
            pinned.pin().map(|pin| {
                pin.dragging
                    .is_some_and(|drag| matches!(drag.action, PinDragAction::Resize(_)))
            })
        })
        .unwrap_or(false)
}

/// Set the cursor for the pointer's place on a pinned window; returns whether this app set it.
///
/// GOTCHA: `WM_SETCURSOR` carries no point (`lParam` = hit-test code in the low word, mouse message
/// in the high word); the point comes from `GetCursorPos` (`cursor_screen_point`) and edges are
/// judged against the live window rect (`window_origin`), never the pin's remembered box.
///
/// CONTRACT: `IDC_SIZEALL` while moving/panning; edge/corner from `pin_resize_edge`
/// (`edge.left == edge.top` -> `IDC_SIZENWSE` for NW/SE, else `IDC_SIZENESW`; single axis ->
/// `IDC_SIZEWE`/`IDC_SIZENS`); a pinned sound's playlist band -> `IDC_SIZENS`
/// (`pin_playlist::edge_at`). Returns `false` when no cursor is set (caller falls back to the arrow).
pub(super) unsafe fn pinned_set_cursor(hwnd: HWND) -> bool {
    let Some(point) = cursor_screen_point() else {
        return false;
    };
    let Some(origin) = window_origin(hwnd) else {
        return false;
    };

    let (frame, hovering, dragging) = {
        let Some(pinned) = pin_state() else {
            return false;
        };
        let Some(pin) = pinned.pin() else {
            return false;
        };
        if pin.collapsed {
            return false;
        }

        (
            pin.frame,
            // GOTCHA: judge edges against the live window size, not the pin's remembered box; after
            // a maximize/display change/swap the remembered size can differ, making the whole middle
            // read as an edge (see `pin_resize_edge`; same rule as `begin_pin_drag` and
            // `pinned_press_on`).
            pin_resize_edge(
                (origin.2.max(1), origin.3.max(1)),
                pin.dpi,
                point.0 - origin.0,
                point.1 - origin.1,
            ),
            pin.dragging.map(|drag| drag.action),
        )
    };

    // A pinned sound's playlist band is the only area resized by height: its top/bottom edges use
    // `IDC_SIZENS`, except the card's four window buttons keep the top rows (`pin_playlist::edge_at`;
    // `src/text/pin_chrome/playlist.rs::playlist_edge_at`). Only when no drag is active.
    if dragging.is_none() && pin_playlist::edge_at(point.0 - origin.0, point.1 - origin.1).is_some()
    {
        if let Ok(cursor) = LoadCursorW(None, IDC_SIZENS) {
            SetCursor(cursor);
        }
        return true;
    }

    // While a drag is active the cursor reflects the gesture, not what lies under the pointer:
    // Move/Pan -> `IDC_SIZEALL`, Resize -> the edge being pulled, wherever the pointer has gone.
    let edge = match dragging {
        Some(PinDragAction::Move) | Some(PinDragAction::Pan { .. }) => {
            if let Ok(cursor) = LoadCursorW(None, IDC_SIZEALL) {
                SetCursor(cursor);
            }
            return true;
        }
        Some(PinDragAction::Resize(edge)) => edge,
        None if frame != PinFrame::None => match hovering {
            Some(edge) => edge,
            None => return false,
        },
        None => return false,
    };

    let named = if edge.horizontal() && edge.vertical() {
        // left+top or right+bottom -> NW-SE diagonal; the other two corners -> NE-SW.
        if edge.left == edge.top {
            IDC_SIZENWSE
        } else {
            IDC_SIZENESW
        }
    } else if edge.horizontal() {
        IDC_SIZEWE
    } else {
        IDC_SIZENS
    };

    if let Ok(cursor) = LoadCursorW(None, named) {
        SetCursor(cursor);
    }
    true
}

/// Begin a pin-window drag for a left press that landed on the engine's window over a pin's media
/// band.
///
/// The engine draws documents in a browser window above the pin's own, so a press there never
/// reaches the pin's window procedure (`pinned_content_is_the_pins`); this reads the press from the
/// hook's published count and begins the drag `pinned_engine_press_action` derives from the same
/// geometry as a press on the pin itself. `delivered = false` marks it hook-carried: its end is read
/// from the button level in `settle_pinned_engine_drag`, not from a `WM_LBUTTONUP` that is not
/// guaranteed to arrive.
///
/// Left alone: a press already released before the tick (a click, left to the page), a collapsed pin
/// (bubble only), a scripted page (`webview_preview::page_runs`), or a pointer not over the engine
/// window (`engine_window_is_at`).
///
/// INVARIANT: `*seen_presses` is latched to the hook's monotonic `pin_media_press_count()` on every
/// new count, so one press starts one drag (not one per tick); `left_button_down()` gates the level.
pub(super) unsafe fn settle_pinned_engine_press(hwnd: HWND, seen_presses: &mut u64) {
    let presses = pin_media_press_count();

    if presses == *seen_presses {
        return;
    }
    *seen_presses = presses;

    // Press already released before the tick: a click left to the page, nothing to drag.
    if !left_button_down() {
        return;
    }

    // Collapsed pin leaves only the bubble and the listing; nothing of the engine's is up.
    if pin_is_collapsed() {
        return;
    }

    // Ask the engine for the document actually on screen, not the pin's mid-swap record.
    let Some(shown) = webview_preview::showing_path() else {
        return;
    };

    if webview_preview::page_runs(&shown) {
        return;
    }

    // Engine window or a browser child window inside it (same test as `cursor_preview_hover`).
    let Some(point) = cursor_screen_point() else {
        return;
    };
    if !engine_window_is_at(point.0, point.1) {
        return;
    }

    let Some((window, dpi, frame)) = pinned_window_frame() else {
        return;
    };

    // ORDER: begin the drag before taking focus — pointer capture must precede the synchronous
    // window/keyboard work of `pin_take_focus`, same order as `pin_input::press_the_pin`. The press
    // makes the pin the active window whichever part of it was pressed.
    begin_pin_drag(
        hwnd,
        &Win32PinWindow,
        pinned_engine_press_action(window, dpi, frame, point),
        false,
    );
    pin_take_focus(hwnd, &Win32PinWindow);
}

/// Raise the pinned window to the front of its band on a left press on any preview window.
///
/// Read from the hook's press count because the press can go to a window this procedure never sees
/// (the engine's page over the pin's band, or a film outside it). `WindowFromPoint` names the window
/// under the pointer; the press is the preview's if `is_preview_window(under)`, `VIDEO_HWND`, or
/// `engine_window_is_at`. `put_pin_at_the_front` answers the foreground refusal a press otherwise
/// gets after another window was clicked (see `pin_take_focus`).
///
/// Drag/card-button work is not handled here; a press on the engine page begins its own drag in
/// `settle_pinned_engine_press`.
pub(super) unsafe fn settle_pinned_press(hwnd: HWND, seen_presses: &mut u64) {
    let presses = pin_media_press_count();

    if presses == *seen_presses {
        return;
    }
    *seen_presses = presses;

    if !pinned() || pin_is_collapsed() {
        return;
    }

    let Some(point) = cursor_screen_point() else {
        return;
    };

    // Ask the desktop which window took the press; film/page presses never reach this procedure.
    use windows::Win32::UI::WindowsAndMessaging::WindowFromPoint;

    let under = WindowFromPoint(POINT {
        x: point.0,
        y: point.1,
    })
    .0 as isize;
    let film = VIDEO_HWND.load(Ordering::SeqCst);

    let pressed_the_preview = is_preview_window(under)
        || (film != 0 && film == under)
        || engine_window_is_at(point.0, point.1);

    // Trace raw handles: a press can land on a browser child window, so the exact HWNDs (under,
    // real pin, film) identify which window took it. `begin_pin_drag` traces only its early return.
    note_pin_trace!(
        "pin press read at {},{} under {:?} pin {:?} film {:?} preview {}",
        point.0,
        point.1,
        under,
        pin_real_window::real_pin_window(),
        film,
        is_preview_window(under) as u8,
    );

    if pressed_the_preview {
        put_pin_at_the_front(hwnd);
    }
}

/// Whether the window under a screen point belongs to the document the engine is drawing.
///
/// GOTCHA: WebView2 draws into a child window one or two levels down, so equality alone never
/// matches; `the_engines_window` also accepts any `IsChild` descendant of the host or any window
/// owned by `webview_preview::browser_pid()` (a browser window outside the host tree is still the
/// page). Same rule as `cursor_preview_hover` in `src/ui/preview_window/hover_facts.rs`.
pub(super) fn engine_window_is_at(x: i32, y: i32) -> bool {
    unsafe {
        use windows::Win32::UI::WindowsAndMessaging::{
            GetWindowThreadProcessId, IsChild, WindowFromPoint,
        };

        let under = WindowFromPoint(POINT { x, y });
        if under.is_invalid() {
            return false;
        }

        let engine = webview_preview::showing_hwnd();
        let mut pid = 0u32;
        let _ = GetWindowThreadProcessId(under, Some(&mut pid));

        the_engines_window(
            engine != 0 && under.0 as isize == engine,
            engine != 0 && IsChild(HWND(engine as *mut _), under).as_bool(),
            pid,
            webview_preview::browser_pid(),
        )
    }
}

/// Pure predicate behind `engine_window_is_at`: `is_host || is_child || (browser_pid != 0 && pid ==
/// browser_pid)`. CONTRACT: an unknown browser (`browser_pid == 0`) never matches by pid.
pub(super) fn the_engines_window(
    is_host: bool,
    is_child: bool,
    pid: u32,
    browser_pid: u32,
) -> bool {
    is_host || is_child || (browser_pid != 0 && pid == browser_pid)
}

/// Whether the left button is down, as the Explorer hook published it (`PIN_MEDIA_LEFT_DOWN`).
///
/// GOTCHA: `GetAsyncKeyState`'s press bit is consumed by any reader on any thread; reading it here
/// took clicks away from the Explorer hook (`src/shell/explorer_hook/input.rs`), which drives
/// `Pin Mode → Update Preview`. The hook is the single reader and publishes once per tick; the
/// preview loop only reads the published state.
pub(super) fn left_button_down() -> bool {
    PIN_MEDIA_LEFT_DOWN.load(Ordering::Acquire)
}

/// Whether the left button is down *now*, without consuming the hook's press bit.
///
/// WHY: the published level can be a tick stale; a press read against a stale "up" starts a second
/// drag over the first, re-anchoring `from` where the hand is (guard in `begin_pin_drag`; see
/// `pin_capture_lost`). A cold player building its first frame stretches the hook tick further.
/// UNIT: `GetKeyState(VK_LBUTTON)` high bit (`0x8000`), asked on this thread (which pumps messages
/// every tick) and spending nothing, unlike `GetAsyncKeyState` (see `left_button_down`).
/// CONTRACT (test): `src/ui/preview_window/tests/probes.rs::the_button_is_pressed_now` answers the
/// stand-in set by `the_button_is_down_now`; unset falls back to `left_button_down()`.
pub(super) fn the_left_button_is_down_now() -> bool {
    #[cfg(test)]
    let down = super::tests::probes::the_button_is_pressed_now(left_button_down());
    #[cfg(not(test))]
    let down = unsafe { GetKeyState(VK_LBUTTON.0 as i32) } as u16 & 0x8000 != 0;

    down
}

/// Whether `hwnd` holds the pointer capture (`GetCapture() == hwnd`; nonzero handle required).
///
/// INVARIANT: capture is taken in `begin_pin_drag` and released in `finish_pin_drag` /
/// `release_the_pointer`, so holding it witnesses a hand that has not let go even when the published
/// button level is stale. Tests stand in via
/// `src/ui/preview_window/tests/probes.rs::the_pointer_is_held_by` (read by `the_pointer_is_held`).
fn the_window_holds_the_pointer(hwnd: HWND) -> bool {
    #[cfg(test)]
    let held = super::tests::probes::the_pointer_is_held();
    #[cfg(not(test))]
    let held = unsafe { GetCapture() }.0 as isize;

    hwnd.0 as isize != 0 && held == hwnd.0 as isize
}

/// Whether the left button is still down by either reading (live `GetKeyState` or hook-published).
///
/// CONTRACT: down if either says down (a stale reading must not end a held drag early); up only if
/// both say up, so a drag can end up to one hook tick late.
pub(super) fn the_hand_is_on_the_button() -> bool {
    the_left_button_is_down_now() || left_button_down()
}

/// Publish the hook's left-button down state and press count for pin press handling.
///
/// Called once per hook tick by `src/shell/explorer_hook/input.rs::pinned_mouse_buttons`, pinned or
/// not. ORDER: level store is `Release`, press-count `fetch_add` is `AcqRel`; readers use `Acquire`.
/// CONTRACT: `PIN_MEDIA_LEFT_PRESSES` is monotonic and wraps only at u64 overflow.
pub fn publish_pin_media_press(down: bool, pressed: bool) {
    PIN_MEDIA_LEFT_DOWN.store(down, Ordering::Release);

    if pressed {
        PIN_MEDIA_LEFT_PRESSES.fetch_add(1, Ordering::AcqRel);
    }
}

/// Monotonic count of left presses the Explorer hook has seen (`PIN_MEDIA_LEFT_PRESSES`).
///
/// WHY a counter rather than a bit: the hook publishes faster than the preview tick polls, so a
/// press+release between ticks leaves a level unchanged; the counter still advances.
pub(super) fn pin_media_press_count() -> u64 {
    PIN_MEDIA_LEFT_PRESSES.load(Ordering::Acquire)
}

/// Snapshot `(window_box, dpi, frame)` of the standing pin under one lock; `None` when no pin is up.
/// Used for a press that landed on the engine's window over the pin's media band.
pub(super) fn pinned_window_frame() -> Option<(ScreenRegion, u32, PinFrame)> {
    let pinned = pin_state()?;
    let pin = pinned.pin()?;
    Some((pin.window_box(), pin.dpi, pin.frame))
}

/// Drag action for a press on the engine window over the pin's media band: `Resize` on an edge of
/// the pin's frame, `Move` anywhere else.
///
/// CONTRACT: the same edge-first rule as `pin_input::pinned_press_on` — edge via `pin_resize_edge`
/// (only when `frame != PinFrame::None`), then `Move` — but resolved against the remembered pin
/// window size and dpi, while `pinned_press_on` uses the live
/// `pin_film_thumbnail::client_size(hwnd)` with the remembered size only as fallback; the two can
/// disagree after a maximize, display change or swap-held box. `point` is in screen coordinates;
/// the pin window origin is subtracted. (The window procedure's press is `pinned_press_on`;
/// `pinned_press` is its cfg(test) wrapper.)
pub(super) fn pinned_engine_press_action(
    window: ScreenRegion,
    dpi: u32,
    frame: PinFrame,
    point: (i32, i32),
) -> PinDragAction {
    if frame != PinFrame::None {
        let size = ((window.2 - window.0).max(1), (window.3 - window.1).max(1));
        if let Some(edge) = pin_resize_edge(size, dpi, point.0 - window.0, point.1 - window.1) {
            return PinDragAction::Resize(edge);
        }
    }

    PinDragAction::Move
}

/// Begin a drag for a left press: record the `PinDrag` in the pin state, then take the pointer.
///
/// INVARIANT: `window.capture` is called only after `pin.dragging` is installed; when the install
/// is refused (no pin state: poisoned lock or no pin; or the pin was taken down since the press
/// was read), no capture is taken and `window.release_capture(hwnd)` lets go of any the window
/// still holds
/// (`src/ui/preview_window/tests/pin_keys.rs::a_press_takes_the_pointer_for_its_drag_and_a_drag_it_cannot_begin_lets_it_go`).
/// Capture without a drag record would never be released by `finish_pin_drag`: every mouse message
/// on the desktop would go to this window and the cursor would keep the last edge shape until
/// another window captured the pointer.
///
/// INVARIANT: a button-down arriving while `pin.dragging` is already `Some` is an echo (not a new
/// gesture) when the button still reads down or this window still holds capture
/// (`the_hand_is_on_the_button`, `the_window_holds_the_pointer`); it is ignored. Re-anchoring
/// `from`/`window` on the echo would leave `apply_pin_drag` zero travel, so the window would follow
/// only the sliver after the last echo. A real re-press has a release in between, which
/// `finish_pin_drag` already consumed.
///
/// CONTRACT: `PinWindow` supplies pointer position, live window box and capture calls.
pub(super) fn begin_pin_drag(
    hwnd: HWND,
    window: &dyn PinWindow,
    action: PinDragAction,
    delivered: bool,
) {
    let hwnd = hwnd.0 as isize;

    // Echo guard (see INVARIANT above): ignore a button-down while a drag is in hand and the hand
    // still holds it — live reading or held capture. The live reading covers a stale hook tick
    // while a cold player builds its first frame (`the_left_button_is_down_now`).
    let a_drag_is_in_hand = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.dragging.is_some()))
        .unwrap_or(false);
    if a_drag_is_in_hand
        && (the_hand_is_on_the_button() || the_window_holds_the_pointer(HWND(hwnd as *mut _)))
    {
        note_pin_trace!("pin press carried on: a drag is already in hand");
        return;
    }

    let Some(from) = window.pointer() else {
        return;
    };
    // Live screen box, not the pin's remembered box: a window moved/maximized since the pin
    // recorded its box would otherwise begin a resize from the old origin and snap back on the
    // first step (see `apply_pin_drag`).
    let Some(window_box) = window.window_box(hwnd) else {
        return;
    };

    let installed = pin_state()
        .and_then(|mut pinned| {
            let pin = pinned.pin_mut()?;
            pin.dragging = Some(PinDrag {
                from,
                window: window_box,
                action,
                delivered,
                // Sentinel: not carried to any pointer position yet (`apply_pin_drag` skips equal
                // positions; no real cursor position equals `i32::MIN`).
                carried: (i32::MIN, i32::MIN),
            });
            Some(pin.dragging)
        })
        .is_some();

    if installed {
        window.capture(hwnd);
        // Gestures never touch the film player: the film is a thumbnail of a source window no
        // gesture moves, so a click/drag/resize/end is only this app's own window work — no key, no
        // kill, no relaunch (see `pin_film_thumbnail`).
        //
        // Assert the band once per drag, never per step: `band_place` answers from settings, not from
        // the drag box, and re-asserting per pointer move was a DWM reorder per move for a window
        // already in its band (see `apply_pin_drag` and `finish_pin_drag`).
        //
        // SAFETY: the handle is the window carrying the drag (pin's own or the one it stands in);
        // `SetWindowPos` accepts any HWND and reports failure rather than faulting.
        unsafe {
            pin_film_host::place_the_pin_in_the_band(HWND(hwnd as *mut _), band_place());
        }
        // The source window is not touched anywhere in the gesture: its box was fixed at adoption
        // and the Shell stretches it into the pin host's destination box (`pin_film_thumbnail`).
    } else {
        window.release_capture(hwnd);
    }
}

/// Release the drag's pointer capture through the `PinWindow` seam.
///
/// GOTCHA: `ReleaseCapture` synchronously re-enters this thread's window procedure with
/// `WM_CAPTURECHANGED` -> `pin_capture_lost` before returning (see
/// `src/ui/preview_window/pin_geometry.rs::release_pin_capture`, which releases only when
/// `GetCapture() == hwnd`). `finish_pin_drag` takes `pin.dragging` before calling this so the
/// re-entrant settle sees no drag.
pub(super) fn release_the_pointer(window: &dyn PinWindow, hwnd: isize) {
    window.release_capture(hwnd);
}

/// Show or hide the desktop window holding a pinned film's player.
///
/// The handle is the external player's window (`src/ui/preview_window/ffplay_window.rs::video_window_for`
/// for `VIDEO_PID`) or, for a hosted film, the app's own film host: for a hosted film `false` is a
/// no-op and `true` shows the host (`pin_film_host::set_the_pin_film_host_visible(true)`). The only
/// production caller is `hide_pinned_player_window` (`false`) <-
/// `pin_playback::revalidate_shown_replacement`, which un-shows a condemned replacement instead of
/// placing it. A show belongs to the topmost road, which reveals the host directly
/// (`video_playback::ensure_video_window_topmost`).
pub(super) fn set_pinned_player_window_visible(visible: bool) {
    // A film drawn into the pin's host has no desktop window to hide: the host is the picture's
    // window and the band is the hole it shows through. Hiding the host blanks the standing
    // registration (`pin_film_host`). Ask the pairing (pid + film host), not the host alone: a pin
    // that took up a hover's top-level player has an empty host until a relaunch fills it, and that
    // top-level player still has a window.
    if pin_film_host::the_pinned_player_was_begun_in_the_host() {
        // SAFETY: the host is this app's own window; `ShowWindow` accepts any HWND and reports.
        // A hidden host is a hidden film, so only a show is asked of it here.
        if visible {
            unsafe { pin_film_host::set_the_pin_film_host_visible(true) };
        }
        return;
    }

    let Some(hwnd) = video_window_for(VIDEO_PID.load(Ordering::SeqCst)) else {
        return;
    };

    // SAFETY: `hwnd` came from `video_window_for` (pid-checked); `ShowWindow` accepts any HWND and
    // reports failure rather than faulting.
    unsafe {
        let _ = ShowWindow(hwnd, if visible { SW_SHOWNOACTIVATE } else { SW_HIDE });
    }
}

/// Hide the pinned film's player window (`set_pinned_player_window_visible(false)`).
pub(super) fn hide_pinned_player_window() {
    set_pinned_player_window_visible(false);
}

/// Carry (while the button reads down) or end a hook-carried drag (`drag.delivered == false`).
///
/// A drag begun in `settle_pinned_engine_press` has no guaranteed `WM_LBUTTONUP` on this window
/// (the press went to the engine's browser window), so the button level ends it: while
/// `the_hand_is_on_the_button()` call `apply_pin_drag` (which reads `GetCursorPos`, unaffected by
/// capture); when it reads up call `finish_pin_drag`.
///
/// CONTRACT: a delivered drag (`delivered == true`) is left alone — it ends in `pinned_release`.
pub(super) unsafe fn settle_pinned_engine_drag(hwnd: HWND) {
    let Some(drag) = pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging))
    else {
        return;
    };

    if drag.delivered {
        return;
    }

    if the_hand_is_on_the_button() {
        apply_pin_drag(hwnd);
        return;
    }

    // No final apply here: the last applied position is from the previous tick's `apply_pin_drag`;
    // `pinned_release` (the delivered-drag road) is not reached for a hook-carried drag.
    finish_pin_drag(hwnd, &Win32PinWindow);
}

/// Whether the current drag is hook-carried (`delivered == false`): begun by
/// `settle_pinned_engine_press`, ended from the button level in `settle_pinned_engine_drag`.
pub(super) fn pin_drag_is_carried() -> bool {
    carried_drag().is_some_and(|drag| !drag.delivered)
}

/// Last pointer position the current drag applied, or `(i32::MIN, i32::MIN)` when no drag exists;
/// lets a pass tell whether it moved the window (`carried` is updated by `apply_pin_drag`).
pub(super) fn pin_drag_carried_to() -> (i32, i32) {
    carried_drag()
        .map(|drag| drag.carried)
        .unwrap_or((i32::MIN, i32::MIN))
}

/// Snapshot of the pin's current drag under one lock (`None` when no pin or no drag); covers both
/// delivered and hook-carried drags.
pub(super) fn carried_drag() -> Option<PinDrag> {
    pin_state().and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging))
}

/// Follow a hook-carried pin drag at pointer rate until the hand stops, the deadline passes, or the
/// queue pump re-enters.
///
/// WHY: a document's press is taken by the engine's browser window, so the pin's own window gets no
/// `WM_MOUSEMOVE`. Carried only from the tick it would step at `STATIC_PIN_WAIT_MS` (50 ms, rounded
/// up by the system timer) and read as the window being thrown after the pointer. While the hand
/// moves this loop does not wait: `settle_pinned_engine_drag` applies the live pointer,
/// `pump_window_messages` keeps the window answering, `drain` holds channel messages for the tick.
///
/// Bounds: `PIN_DRAG_HAND_RESTED` (no move for 150 ms ends the carry), `carry.is_exhausted()`
/// (`PIN_DRAG_WAIT_MS` 2000 ms), and a re-entrant pump (`pump_window_messages` returns false).
/// Each pass calls `note_pin_alive` so the watchdog sees the loop alive.
pub(super) unsafe fn carry_pin_drag_with_the_hand(
    hwnd: HWND,
    rx: &Receiver<PreviewMessage>,
) -> CarryOut {
    let mut carry = Carry::begin(PIN_DRAG_WAIT_MS);
    let mut moved_at = Instant::now();

    while pin_drag_is_carried() {
        if carry.is_exhausted() {
            break;
        }
        note_pin_alive();

        let carried_to = pin_drag_carried_to();
        settle_pinned_engine_drag(hwnd);
        if pin_drag_carried_to() != carried_to {
            moved_at = Instant::now();
        } else if moved_at.elapsed() >= PIN_DRAG_HAND_RESTED {
            break;
        }

        // Pump this thread's window queue so the carried window keeps answering; refuses a nested
        // pump (a window procedure pumping the same queue) to avoid dispatching one click twice.
        if !carry.pump_window_messages() {
            break;
        }

        carry.drain(rx);
    }

    carry.finish()
}

/// What a carry found on the loop's channel, for the tick to take up before anything else.
pub(super) type CarryOut = Vec<PreviewMessage>;

/// State of one window drag carried by the loop instead of by its own messages.
///
/// INVARIANT: the carry is a guest in the tick, not the tick — it must return with the window still
/// answering and no preview message lost:
/// - `deadline`: bounded run (`PIN_DRAG_WAIT_MS`); past it the tick carries the drag at its slower pace.
/// - `pumping`: refuses a nested queue drain, so one message is not dispatched twice.
/// - `carried`: preview messages drained during the carry, handed back to the next tick.
///
/// Also reused by the bubble's drag in `src/ui/preview_window/pin_bubble.rs`.
pub(super) struct Carry {
    /// Instant at which the carry stops and hands the drag back to the tick.
    pub(super) deadline: Instant,
    /// Re-entrancy guard: true while this thread's window queue is being drained.
    pub(super) pumping: bool,
    /// Preview messages drained off the channel during the carry, in arrival order.
    pub(super) carried: Vec<PreviewMessage>,
}

impl Carry {
    /// Start a carry that expires `wait_ms` milliseconds from now.
    pub(super) fn begin(wait_ms: u64) -> Self {
        Self {
            deadline: Instant::now() + Duration::from_millis(wait_ms),
            pumping: false,
            carried: Vec::new(),
        }
    }

    /// Whether the deadline has passed; the caller stops carrying and returns to the tick.
    pub(super) fn is_exhausted(&self) -> bool {
        Instant::now() >= self.deadline
    }

    /// Drain this thread's window queue, dispatching messages in place.
    ///
    /// CONTRACT: returns `false` when a drain is already active on this thread (`pumping`), which
    /// ends the carry; a nested drain would dispatch the same message twice (e.g. one caption click
    /// answered twice).
    pub(super) fn pump_window_messages(&mut self) -> bool {
        if self.pumping {
            return false;
        }
        self.pumping = true;
        pump_window_messages();
        self.pumping = false;
        true
    }

    /// Non-blocking drain of the preview channel into `carried`, one message at a time.
    ///
    /// WHY not act here: the tick owns message handling; the carry only holds what arrived while
    /// the hand moves.
    pub(super) fn drain(&mut self, rx: &Receiver<PreviewMessage>) {
        while let Some(message) = next_preview_message(rx) {
            self.carried.push(message);
        }
    }

    /// End the carry and hand held messages back in arrival order; the tick processes them first.
    ///
    /// A `Close` or kind switch-off that arrived mid-drag is acted on at the next tick instead of
    /// waiting for the drag to end.
    pub(super) fn finish(self) -> CarryOut {
        self.carried
    }
}

/// End a drag: release capture, request relayout when needed, settle trace, repaint, re-assert the
/// band.
///
/// Shared by `pinned_release` (a delivered drag ended by `WM_LBUTTONUP`) and
/// `settle_pinned_engine_drag` (a hook-carried drag ended from the button level). ORDER:
/// 1. `pin.dragging.take()` then `release_the_pointer` — the `ReleaseCapture` re-entry into
///    `pin_capture_lost` (`WM_CAPTURECHANGED`) must see no drag. Capture starts and ends through
///    the `PinWindow` seam, not direct Win32 calls.
/// 2. On a resize, or a text page whose display-screen height changed, write `PIN_BOX_REQUEST` for
///    the tick to relayout (`relayout_pinned_media`); a film's relayout only refits its host, no
///    player restart.
/// 3. `settle_the_held_frames`, `window.repaint()`, `place_the_pin_in_the_band(hwnd, band_place())`.
///
/// CONTRACT: returns `false` when no drag was recorded; still releases a possibly held capture (a
/// swap rebuild drops the drag without releasing it; see `reconcile_swap_take_up`).
pub(super) fn finish_pin_drag(hwnd: HWND, window: &dyn PinWindow) -> bool {
    let drag =
        pin_state().and_then(|mut pinned| pinned.pin_mut().and_then(|pin| pin.dragging.take()));
    let Some(drag) = drag else {
        // No drag record (e.g. a swap rebuild dropped it): still release any capture a press may
        // have taken, or this window eats desktop mouse input and keeps a stale cursor shape for
        // the rest of the process (see `release_the_pointer`,
        // `pin_playback::reconcile_swap_take_up`).
        release_the_pointer(window, hwnd.0 as isize);
        return false;
    };

    release_the_pointer(window, hwnd.0 as isize);

    // Request a relayout when: (a) the drag was a resize, or (b) a text page's display height
    // changed (font size is a share of the screen height at the pin's centre, so moving between
    // displays of different heights relayouts even with an unchanged box). Consumed by the tick ->
    // `relayout_pinned_media`; a film's relayout only refits its host, never restarts the player.
    let resized = matches!(drag.action, PinDragAction::Resize(_));
    let text_page = CURRENT_MEDIA.lock().ok().is_some_and(|media| {
        media
            .as_ref()
            .is_some_and(|media| media.text_state.is_some())
    });
    if let Some(content) = pinned_content() {
        let height_changed = text_page
            && pin_state()
                .and_then(|mut pinned| {
                    let pin = pinned.pin_mut()?;
                    let screen_height =
                        screen_height_at((content.0 + content.2) / 2, (content.1 + content.3) / 2);
                    if pin.screen_height == screen_height {
                        return None;
                    }
                    pin.screen_height = screen_height;
                    Some(())
                })
                .is_some();

        if resized || height_changed {
            if let Ok(mut request) = PIN_BOX_REQUEST.lock() {
                *request = Some(content);
            }
        }
    }

    // Sum the per-step held-frame counts for the pin trace (`pin_film_thumbnail::settle_the_held_frames`).
    pin_film_thumbnail::settle_the_held_frames();

    // Do not re-show the player here: the film is a thumbnail of a source window the gesture never
    // moved, so it was never hidden. (A show here used to cause the end-of-drag flash over a band
    // whose first composited frame had not landed.)
    window.repaint();
    // Re-assert the band only at drag begin/end (see `begin_pin_drag`); `apply_pin_drag` never calls
    // `place_the_pin_in_the_band`, avoiding a DWM reorder per pointer move.
    // SAFETY: `hwnd` is the window carrying the drag; `SetWindowPos` accepts any HWND and reports.
    unsafe {
        pin_film_host::place_the_pin_in_the_band(hwnd, band_place());
    }
    true
}

/// Settle pointer gestures after this window lost the capture (`WM_CAPTURECHANGED`).
///
/// Windows sends `WM_CAPTURECHANGED` to the window that lost the capture whether it released it
/// itself or another window took it, and nothing can tell the two apart here; it is the only notice
/// a gesture gets when it does not end in this window's own `WM_LBUTTONUP` (clicking another
/// window, another app's dialog, the watchdog ending the pin mid-drag; see `release_pin_capture`).
///
/// Clears: drag record (unless the hand is still on the button — see below), caption press,
/// transport press/seek/hover, volume knob drag/held, FPS seek/drag/held, playlist band drag, and
/// the card's menu window. Does NOT release capture: Windows has already moved it.
pub(super) fn pin_capture_lost(window: &dyn PinWindow) {
    // Capture loss is the drag's other settle end; sum held-frame counts as at a release.
    pin_film_thumbnail::settle_the_held_frames();

    // Read the FPS seek frame before clearing state: a scrub whose capture was taken away never
    // reaches its release, so a preview frame and a playhead hold would remain (a picture frozen on
    // a frame shown only while the hand was on the track). Settled after the lock drops via
    // `settle_the_picture_on` and `hold_the_picture_on_its_frame(false)`.
    let mut left_on = None;
    if let Some(mut pinned) = pin_state() {
        if let Some(pin) = pinned.pin_mut() {
            // GOTCHA: capture taken while the button is still down is not the hand letting go. A
            // player started by a step creates its own window on this desktop and can take capture
            // as it starts; dropping the drag there would make the pin unmovable until the player
            // finishes starting. Keep the drag and mark it hook-carried (`delivered = false`) so
            // `settle_pinned_engine_drag` / `carry_pin_drag_with_the_hand` follow the button level
            // and end it on release. `the_hand_is_on_the_button` covers a stale hook tick.
            if pin.dragging.is_some() && the_hand_is_on_the_button() {
                if let Some(drag) = pin.dragging.as_mut() {
                    drag.delivered = false;
                }
            } else {
                pin.dragging = None;
            }
            // Caption press cleared: the release that would click it will go elsewhere
            // (`pinned_release`).
            pin.pressed = None;
            pin.transport.pressed = None;
            pin.transport.seeking = None;
            pin.transport.hovered = None;
            // Volume knob released: the pointer is elsewhere, and the tick closes the popup once the
            // pointer leaves it (`refresh_pin_volume`).
            pin.volume.dragging = false;
            pin.volume.held = None;
            // FPS seek state also goes with the capture; a hold left standing would freeze the picture
            // forever (`hold_the_picture_on_its_frame`).
            left_on = pin.fps.seeking_frame;
            pin.fps.seeking = None;
            pin.fps.seeking_frame = None;
            pin.fps.dragging = false;
            pin.fps.held = None;
        }
    }
    if let Some(frame) = left_on {
        settle_the_picture_on(frame);
    }
    hold_the_picture_on_its_frame(false);

    // Playlist band drag state: the edge no longer follows the hand once capture is gone.
    pin_playlist::the_capture_was_lost();

    // Card menu: its panels live in a separate window (`pin_menu_window`) and hold capture while
    // up; a capture lost elsewhere leaves a menu that cannot be answered or dismissed by a press on
    // the card, so close it (`close_pin_menu`).
    unsafe { close_pin_menu(HWND(window.hwnd() as *mut _)) };
}
