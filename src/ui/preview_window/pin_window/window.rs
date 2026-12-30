//! `PinWindow` seam for pin teardown/drag actions and its `#[cfg(test)]` recorder.
//!
//! Two adapters: `RecordedPinWindow` (tests; records calls, touches no OS state) and
//! `Win32PinWindow` (`src/ui/preview_window/pin_lifecycle.rs`; production, loop thread). Lifecycle
//! and state stay in the parent `src/ui/preview_window/pin_window.rs`: `Reason::exit` picks
//! `PinExit`, `end_pin` runs the window calls, returning `PinHide` to the caller.

#[cfg(test)]
use std::sync::Mutex;

use super::ScreenRegion;

/// One window operation (or Windows-required pair) a road out of a pin may ask for.
///
/// Each method is a thin Win32 query/operation (or slot read); sequencing and policy stay in the
/// caller so tests can assert the call order through `RecordedPinWindow`.
///
/// UNIT: handles are `isize` raw pointers (same reason as `NOACTIVATE_WAKE` in
/// `src/ui/preview_window/ffplay_window.rs`: `HANDLE` is not `Sync` across threads); `0` means no
/// window (matches `HWND(0)`, a failed `GetCapture`, and `SetFocus(None)`).
pub(crate) trait PinWindow {
    /// HWND of the window the pin is drawn in (`pin_lifecycle::pinned_window`), or `0` when none.
    fn hwnd(&self) -> isize;

    /// Desktop foreground HWND (`GetForegroundWindow`), or `0` when there is none.
    ///
    /// Queried through the seam so `end_pin`'s keyboard-less path is testable without a desktop:
    /// `src/ui/preview_window/pin_window.rs::give_back_a_foreground_that_is_ours` is the only
    /// reader (called from `end_pin` when `PinEnded::keyboard` is `None`).
    ///
    /// CONTRACT: read-only query, not recorded in `RecordedPinWindow::calls`; the recorder
    /// returns its `front` field.
    fn foreground(&self) -> isize;

    /// Current pointer position in screen coordinates, or `None` if `GetCursorPos` fails.
    ///
    /// WHY live query, not mouse-message coordinates: during a resize the window's own origin
    /// moves, so message deltas are measured in a frame the window has itself moved.
    /// `begin_pin_drag` reads this before installing the drag or taking capture.
    ///
    /// UNIT: screen px `(x, y)`.
    fn pointer(&self) -> Option<(i32, i32)>;

    /// Live window rect (`GetWindowRect`) as `ScreenRegion` `(left, top, right, bottom)`, or
    /// `None` if the rect cannot be read.
    ///
    /// WHY live rect, not `PinnedPreview::window_box`: a window dragged/maximized since the pin
    /// recorded its box would start a resize from the old origin and snap back when an edge is
    /// pulled (`begin_pin_drag` stores it as `PinDrag::window`; `apply_pin_drag` moves from it).
    ///
    /// UNIT: screen px.
    fn window_box(&self, hwnd: isize) -> Option<ScreenRegion>;

    /// `SetCapture(hwnd)`: route mouse input to this window until released/lost.
    ///
    /// GOTCHA: capture is per-thread; `begin_pin_drag` calls this only after installing `PinDrag`
    /// on the loop thread that receives `WM_CAPTURECHANGED`. Return value ignored.
    fn capture(&self, hwnd: isize);

    /// Release pointer capture only if `GetCapture() == hwnd`
    /// (`pin_geometry::release_pin_capture`); no-op for any other window.
    fn release_capture(&self, hwnd: isize);

    /// Set/clear `WS_EX_NOACTIVATE` on `hwnd` (`pin_model::pin_set_focusable`); dead handle is a
    /// no-op.
    fn set_focusable(&self, hwnd: isize, focusable: bool);

    /// `SetFocus(hwnd)`; `0` drops this thread's focus (`hand_keyboard_back` calls `set_focus(0)`
    /// before restoring the style). Refusal returns null and is ignored.
    fn set_focus(&self, hwnd: isize);

    /// `SetForegroundWindow(hwnd)`; refusal is ignored (foreground lock). Callers:
    /// `pin_model::pin_take_focus` (pin) and `pin_window::hand_keyboard_back` /
    /// `give_back_a_foreground_that_is_ours` (hand-back target).
    fn set_foreground(&self, hwnd: isize);

    /// Hide pin windows, popups, band siblings (player/film host/webview), taskbar stand-in and
    /// bubble; clear taskbar still/picture (`Win32PinWindow::hide_pin_windows`:
    /// `hide_pinned_windows` + `hide_pin_taskbar` + `hide_minimized_pin` +
    /// `forget_the_pin_picture`).
    ///
    /// Caller: watchdog fallback in `src/ui/preview_window/tick.rs` when the loop has stopped
    /// (`PinHide::OnItsOwnThread`); the loop road returns `PinHide::WithTheTakeDown` and its
    /// later hide handles the windows.
    ///
    /// GOTCHA: the watchdog spawns a thread for this; never call it on the dead loop thread.
    fn hide_pin_windows(&self);

    /// Hide the round bubble and taskbar stand-in (`hide_minimized_pin`), then destroy the
    /// stand-in (`close_pin_taskbar`).
    ///
    /// WHY separate from `hide_pin_windows`: a collapsed pin's bubble is not part of the
    /// ordinary hover take-down, so `end_pin`'s `PinExit::Loop` arm calls this explicitly.
    fn hide_pin_bubble(&self);

    /// Show (creating on first use) the round bubble centred on `anchor` (normally the pin's
    /// minimize box); `pin_bubble::show_pin_bubble`.
    fn show_pin_bubble(&self, anchor: ScreenRegion);

    /// Destroy live and retired bubble HWNDs and clear bubble state
    /// (`pin_bubble::destroy_pin_bubble`; its bool result is ignored through the seam).
    fn destroy_pin_bubble(&self);

    /// Install/update the pin surface at `box_` during install or media swap.
    ///
    /// CONTRACT: `Win32PinWindow` ignores `box_` and calls `show_pinned_window` on its current
    /// `hwnd`; `RecordedPinWindow` records `PinWindowCall::InstallPinSurface(box_)`. Caller:
    /// `pin_install::install_pin_surface_on` (test seam).
    #[allow(dead_code)]
    fn install_pin_surface(&self, box_: ScreenRegion);

    /// Repaint the pin window as it stands (`render_layered_preview(hwnd)`; no-op on invalid
    /// handle).
    ///
    /// Caller: `pin_drag::finish_pin_drag` after releasing capture, so the window draws at the
    /// box the hand left it at. On the seam so a drag test can assert the repaint without a
    /// real HWND.
    fn repaint(&self);

    /// `PostMessageW(hwnd, message, 0, 0)`: queue a message without waiting for the loop.
    ///
    /// Caller: `end_pin`'s watchdog arm posts `WM_PIN_RELEASE_POINTER`; a dead/`0` `hwnd`
    /// returns FALSE and is ignored.
    fn post(&self, hwnd: isize, message: u32);
}

/// One recorded `PinWindow` call, in execution order.
///
/// WHY ordered list: roads differ by order, notably capture release before state teardown —
/// `ReleaseCapture` synchronously delivers `WM_CAPTURECHANGED` back into this thread's window
/// procedure, which looks the pin up to end a drag (`pin_window::end_pin`).
#[cfg(test)]
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PinWindowCall {
    /// `pointer()` answer: `Some((x, y))` screen px, or `None` on refusal.
    Pointer(Option<(i32, i32)>),
    /// `window_box(hwnd)` answer: `Some(ScreenRegion)`, or `None` on refusal.
    WindowBox(Option<ScreenRegion>),
    /// `capture(hwnd)`: `SetCapture` asked for this window.
    Capture,
    ReleaseCapture,
    SetFocusable {
        focusable: bool,
    },
    SetFocus,
    SetForeground,
    /// `hide_pin_windows()`: pin windows/popups/band siblings/taskbar stand-in/bubble hidden.
    ///
    /// Recorded, not run inside `end_pin`, because the watchdog road runs the hide on its own
    /// spawned thread (`src/ui/preview_window/tick.rs`), not on the dead loop thread.
    HidePinWindows,
    /// `hide_pin_bubble()`: bubble + taskbar stand-in hidden on `end_pin`'s loop road.
    HidePinBubble,
    /// `show_pin_bubble(anchor)`: bubble shown/created at `anchor`.
    ShowPinBubble(ScreenRegion),
    /// `destroy_pin_bubble()`: bubble HWNDs destroyed and bubble state cleared.
    DestroyPinBubble,
    /// `install_pin_surface(box_)`: pin surface installed/updated at `box_`.
    InstallPinSurface(ScreenRegion),
    /// `repaint()`: pin window drawn at its current box (drag end, after release).
    Repaint,
    Post(u32),
}

/// Test adapter for `PinWindow`: records each call (`calls`) instead of calling Win32 and
/// answers configured `hwnd`/pointer/box/foreground values.
///
/// CONTRACT: `new(0)` models no window, exercising `hwnd == 0` branches a live desktop rarely
/// hits; `calls` is append-only in call order; poisoned mutexes drop records and return empty
/// vectors rather than panic.
#[cfg(test)]
pub(crate) struct RecordedPinWindow {
    hwnd: isize,
    /// `pointer()` answer; `None` models a refused `GetCursorPos` (drag bails before capture).
    pointer: Option<(i32, i32)>,
    /// `window_box()` answer; `None` models a refused `GetWindowRect` (drag bails before capture).
    box_: Option<ScreenRegion>,
    calls: Mutex<Vec<PinWindowCall>>,
    /// Targets of `set_foreground` in call order. Separate from `calls` because
    /// `PinWindowCall::SetForeground` carries no handle; `handed_the_keyboard_to` reads it.
    /// (Also collects `pin_take_focus`'s foreground call on the pin itself.)
    foreground: Mutex<Vec<isize>>,
    /// Value `foreground()` returns; defaults `0`. Set via `with_the_window_in_front` because a
    /// test cannot reliably make its own window the desktop foreground.
    front: isize,
    /// Bubble HWND transition counts `(created, destroyed, alive)`; see `bubble_lifecycle()`.
    bubble_lifecycle: Mutex<(u32, u32, bool)>,
}

#[cfg(test)]
impl RecordedPinWindow {
    /// Recorder for handle `hwnd` (`0` = no window); pointer/box `None`, front `0`.
    pub(crate) fn new(hwnd: isize) -> Self {
        Self::with(hwnd, None, None)
    }

    /// Recorder with explicit `pointer()`/`window_box()` answers.
    ///
    /// CONTRACT: `None` models a refused `GetCursorPos`/`GetWindowRect`; `begin_pin_drag` reads
    /// both before installing the drag or taking capture, so pointer `None` records only
    /// `Pointer(None)`, box `None` records `Pointer(Some(..))` then `WindowBox(None)`, and neither
    /// records `Capture` (test:
    /// `src/ui/preview_window/tests/pin_keys.rs::a_press_that_cannot_be_measured_takes_nothing_at_all`).
    pub(crate) fn with(
        hwnd: isize,
        pointer: Option<(i32, i32)>,
        box_: Option<ScreenRegion>,
    ) -> Self {
        Self {
            hwnd,
            pointer,
            box_,
            calls: Mutex::new(Vec::new()),
            foreground: Mutex::new(Vec::new()),
            front: 0,
            bubble_lifecycle: Mutex::new((0, 0, false)),
        }
    }

    /// Bubble transitions `(created, destroyed, alive)`: increments only on dead->alive
    /// (`show_pin_bubble`) and alive->dead (`destroy_pin_bubble`); same-state calls are idempotent.
    pub(crate) fn bubble_lifecycle(&self) -> (u32, u32, bool) {
        self.bubble_lifecycle
            .lock()
            .map(|state| *state)
            .unwrap_or((0, 0, false))
    }

    /// Set the value `foreground()` returns (`front`; `0` = none).
    ///
    /// Only `PinWindow::foreground` reads it; `end_pin`'s keyboard-less arm asks it via
    /// `give_back_a_foreground_that_is_ours` (test:
    /// `src/ui/preview_window/pin_window/tests.rs::the_keyboard_is_never_handed_to_a_window_that_is_gone_or_one_of_ours`).
    pub(crate) fn with_the_window_in_front(mut self, front: isize) -> Self {
        self.front = front;
        self
    }

    /// Clone of recorded calls in order; empty if the lock is poisoned.
    pub(crate) fn calls(&self) -> Vec<PinWindowCall> {
        self.calls
            .lock()
            .map(|calls| calls.clone())
            .unwrap_or_default()
    }

    /// Clone of `set_foreground` targets in order (`foreground` field); empty if lock poisoned.
    pub(crate) fn handed_the_keyboard_to(&self) -> Vec<isize> {
        self.foreground
            .lock()
            .map(|foreground| foreground.clone())
            .unwrap_or_default()
    }

    fn record(&self, call: PinWindowCall) {
        if let Ok(mut calls) = self.calls.lock() {
            calls.push(call);
        }
    }
}

#[cfg(test)]
impl PinWindow for RecordedPinWindow {
    fn hwnd(&self) -> isize {
        self.hwnd
    }

    fn foreground(&self) -> isize {
        self.front
    }

    fn pointer(&self) -> Option<(i32, i32)> {
        let pointer = self.pointer;
        self.record(PinWindowCall::Pointer(pointer));
        pointer
    }

    fn window_box(&self, _hwnd: isize) -> Option<ScreenRegion> {
        self.record(PinWindowCall::WindowBox(self.box_));
        self.box_
    }

    fn capture(&self, _hwnd: isize) {
        self.record(PinWindowCall::Capture);
    }

    fn release_capture(&self, _hwnd: isize) {
        self.record(PinWindowCall::ReleaseCapture);
    }

    fn set_focusable(&self, _hwnd: isize, focusable: bool) {
        self.record(PinWindowCall::SetFocusable { focusable });
    }

    fn set_focus(&self, _hwnd: isize) {
        self.record(PinWindowCall::SetFocus);
    }

    fn set_foreground(&self, hwnd: isize) {
        if let Ok(mut foreground) = self.foreground.lock() {
            foreground.push(hwnd);
        }
        self.record(PinWindowCall::SetForeground);
    }

    fn hide_pin_windows(&self) {
        self.record(PinWindowCall::HidePinWindows);
    }

    fn hide_pin_bubble(&self) {
        self.record(PinWindowCall::HidePinBubble);
    }

    fn show_pin_bubble(&self, anchor: ScreenRegion) {
        if let Ok(mut state) = self.bubble_lifecycle.lock() {
            if !state.2 {
                state.0 += 1;
                state.2 = true;
            }
        }
        self.record(PinWindowCall::ShowPinBubble(anchor));
    }

    fn destroy_pin_bubble(&self) {
        if let Ok(mut state) = self.bubble_lifecycle.lock() {
            if state.2 {
                state.1 += 1;
                state.2 = false;
            }
        }
        self.record(PinWindowCall::DestroyPinBubble);
    }

    fn install_pin_surface(&self, box_: ScreenRegion) {
        self.record(PinWindowCall::InstallPinSurface(box_));
    }

    fn repaint(&self) {
        self.record(PinWindowCall::Repaint);
    }

    fn post(&self, _hwnd: isize, message: u32) {
        self.record(PinWindowCall::Post(message));
    }
}
