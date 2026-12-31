use super::super::tests::the_room_to_itself;
use super::*;

use windows::core::w;
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DestroyWindow, GetShellWindow, GetWindowThreadProcessId, IsWindow,
    WS_EX_TOOLWINDOW, WS_POPUP,
};

/// Every `Reason` variant; each teardown road is asserted for all of them, not a sample.
const EVERY_REASON: [Reason; 5] = [
    Reason::Closed,
    Reason::Asked,
    Reason::SwitchedOff,
    Reason::MediaGone,
    Reason::Hung,
];

/// Fresh `PinnedPreview::for_test()`: `picture.png`, 100x100 at 96 dpi, `PinFrame::Shaped`, `PinChrome::always`, not collapsed.
fn a_pin() -> PinnedPreview {
    PinnedPreview::for_test()
}

/// Install `a_pin()`, claim the keyboard from `behind` (`take_keyboard(behind, true)`), queue `PinCommand::Next`.
fn a_pin_holding_the_keyboard(behind: isize) {
    install(a_pin());
    take_keyboard(behind, true);
    ask_pin(PinCommand::Next);
}

/// A live hidden `STATIC` `WS_POPUP` window owned by this process (10x10 at 0,0).
/// "Ours" (`a_window_of_ours`) = this process, current player, or any recorded player process (`src/ui/preview_window/pin_lifecycle.rs::a_window_of_ours`).
fn a_window_of_this_processs_own() -> HWND {
    // SAFETY: creates a hidden popup of Windows' `STATIC` class on this thread; the HWND is destroyed by the test that made it.
    unsafe {
        CreateWindowExW(
            WS_EX_TOOLWINDOW,
            w!("STATIC"),
            w!(""),
            WS_POPUP,
            0,
            0,
            10,
            10,
            None,
            None,
            None,
            None,
        )
        .expect("a window of this process's own")
    }
}

/// The pin's keyboard claim (`PinUp::keyboard`), or `None` when no pin is `Up` or the slot is empty.
///
/// Reads the claim slot itself via `PinState::keyboard_mut` (not `pin_claims_the_keyboard`'s bool), so tests get `behind` and can tell "pin up, no claim" from "no pin up".
fn keyboard() -> Option<PinKeyboard> {
    match pin_state()?.keyboard_mut() {
        Some(keyboard) => *keyboard,
        None => None,
    }
}

/// `PinState::Ending(reason)` from the last end, or `None` while `Up`/`Down`.
fn why() -> Option<Reason> {
    pin_state()?.reason()
}

/// `end_pin` releases capture before moving `PinState`, and only on `PinExit::Loop`.
///
/// ORDER: `ReleaseCapture` (loop road, `hwnd != 0`) precedes `PIN_STATE.end`; `WM_CAPTURECHANGED` re-enters this thread's window proc -> `src/ui/preview_window/pin_drag.rs::pin_capture_lost`, which locks `PIN_STATE` and settles the pin's drag/press/fps holds. A release after the state moved finds no `PinState::Up` to settle.
/// GOTCHA: capture is per-thread; the watchdog thread holds none, so it must not call `ReleaseCapture` (it would no-op or release another window's capture on that thread) — `PinExit::Watchdog` posts `WM_PIN_RELEASE_POINTER` instead (`PinWindow::post`, posted never sent; `src/ui/preview_window/window_proc.rs` calls `release_pin_capture` when the loop reads it).
///
/// Claim-less call lists: loop = `ReleaseCapture`, `SetFocusable { false }` (`make_the_window_unfocusable_again`), `HidePinBubble`, `DestroyPinBubble`; watchdog = `SetFocusable { false }`, `Post(WM_PIN_RELEASE_POINTER)`. The style restore follows the release on the loop road for the same re-entrancy reason as the state move.
#[test]
fn the_pointer_goes_before_the_state_and_only_where_this_thread_holds_it() {
    let _room = the_room_to_itself();

    install(a_pin());
    let loop_window = RecordedPinWindow::new(0x1000);
    assert_eq!(
        end_pin(Reason::Closed, &loop_window),
        PinHide::WithTheTakeDown
    );
    assert_eq!(
        loop_window.calls(),
        vec![
            PinWindowCall::ReleaseCapture,
            PinWindowCall::SetFocusable { focusable: false },
            PinWindowCall::HidePinBubble,
            PinWindowCall::DestroyPinBubble,
        ],
        "the release is taken while this thread can still end the drag it belongs to"
    );

    install(a_pin());
    let watchdog_window = RecordedPinWindow::new(0x1000);
    assert_eq!(
        end_pin(Reason::Hung, &watchdog_window),
        PinHide::OnItsOwnThread
    );
    assert_eq!(
        watchdog_window.calls(),
        vec![
            PinWindowCall::SetFocusable { focusable: false },
            PinWindowCall::Post(WM_PIN_RELEASE_POINTER),
        ],
        "a watchdog has no capture of its own to release, and cannot wait on the loop's"
    );
}

/// Full ordered window calls each exit road owes a pin that holds the keyboard and has a window.
///
/// Asserts the whole list, not a sample: the two roads used to be separate hand-written copies that drifted (`src/ui/preview_window/pin_window.rs::end_pin` is now the one list).
/// Loop (`Reason::Closed`): `ReleaseCapture`, `SetFocus`, `SetFocusable { false }`, `SetForeground`, `HidePinBubble`, `DestroyPinBubble` (`hand_keyboard_back`, then loop-thread bubble teardown).
/// Watchdog (`Reason::Hung`): `SetFocus`, `SetFocusable { false }`, `SetForeground`, `Post(WM_PIN_RELEASE_POINTER)` — keyboard handed back first, pointer requested by post (the drag is already gone), bubble left to the watchdog's spawned thread (`PinHide::OnItsOwnThread`).
#[test]
fn the_whole_of_what_each_road_owes_the_window() {
    let _room = the_room_to_itself();

    a_pin_holding_the_keyboard(0x2000);
    let loop_window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &loop_window);
    assert_eq!(
        loop_window.calls(),
        vec![
            PinWindowCall::ReleaseCapture,
            PinWindowCall::SetFocus,
            PinWindowCall::SetFocusable { focusable: false },
            PinWindowCall::SetForeground,
            PinWindowCall::HidePinBubble,
            PinWindowCall::DestroyPinBubble,
        ],
        "the loop releases the pointer, hands the keyboard back, and takes the bubble down \
         itself — the ordinary take-down that follows brings the pinned window with it"
    );

    a_pin_holding_the_keyboard(0x2000);
    let watchdog_window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Hung, &watchdog_window);
    assert_eq!(
        watchdog_window.calls(),
        vec![
            PinWindowCall::SetFocus,
            PinWindowCall::SetFocusable { focusable: false },
            PinWindowCall::SetForeground,
            PinWindowCall::Post(WM_PIN_RELEASE_POINTER),
        ],
        "the watchdog hands the keyboard back first — that item is not optional — and asks \
         for the pointer afterwards, because by then the drag it belonged to is gone. The \
         bubble it leaves to the thread of its own that will do the hiding."
    );
}

/// `hwnd == 0` (`PinWindow::hwnd` sentinel for no window): `end_pin` asks the window for nothing handle-bound.
///
/// Guarded on `hwnd != 0`: `release_capture` (loop road) and `post` (watchdog road); `hand_keyboard_back` and `make_the_window_unfocusable_again` return early on `hwnd == 0` (no `SetFocus`/`SetFocusable`/`SetForeground`). Without the guards, `post` targets `HWND(0)` (fails) and `release_capture(0)` reaches `ReleaseCapture` whenever `GetCapture()` is null (`src/ui/preview_window/pin_geometry.rs::release_pin_capture` tests `GetCapture() == hwnd`).
///
/// The bubble is not gated on `hwnd`: the loop road calls `hide_pin_bubble`/`destroy_pin_bubble` anyway, and the watchdog reads the bubble handle from `crate::app::seam::PIN_BUBBLE_HWND` (captured slot, spawned hide). A bubble left up with no pin state would never be taken away.
///
/// State settles regardless (`PinState::end` -> `Ending(reason)`, `publish_pin_up(false)`); test asserts `!pin_is_up()` for every `Reason`.
#[test]
fn a_road_with_no_window_asks_it_for_nothing() {
    let _room = the_room_to_itself();

    for reason in EVERY_REASON {
        install(a_pin());
        take_keyboard(0x2000, true);
        let window = RecordedPinWindow::new(0);
        end_pin(reason, &window);

        let mut expected = Vec::new();
        if reason.exit() == PinExit::Loop {
            expected.push(PinWindowCall::HidePinBubble);
            expected.push(PinWindowCall::DestroyPinBubble);
        }

        assert_eq!(
            window.calls(),
            expected,
            "{reason:?}: nothing is asked of a handle \
            that is not there"
        );
        assert!(!pin_is_up(), "{reason:?}: and the pin is still over");
    }
}

/// INVARIANT: `PIN_STATE` is never held across a window call in `end_pin`.
///
/// `ReleaseCapture` re-enters the window proc with `WM_CAPTURECHANGED` -> `pin_capture_lost`; `SetFocus`/`SetForegroundWindow` re-enter with `WM_ACTIVATE` -> `pin_release_focus` -> `release_keyboard`; both lock the non-reentrant `PIN_STATE` (`src/ui/preview_window/pin_window.rs::PIN_STATE`). `PinState::end` takes `PinUp` out under the lock; `hand_keyboard_back` runs after the guard drops. `LookingWindow` records `pin_state().is_up()` per re-entrant call: `[true, false, false, false]` = capture released while `Up`, then `SetFocus`, `SetFocusable { false }`, `SetForeground` with state `Ending` and the lock free.
#[test]
fn the_pin_s_own_lock_is_not_held_across_a_window_call() {
    let _room = the_room_to_itself();

    a_pin_holding_the_keyboard(0x2000);
    let window = LookingWindow::new();
    end_pin(Reason::Closed, &window);

    assert_eq!(
        window.looked(),
        vec![true, false, false, false],
        "the pointer is let go while the pin is still there to end the drag for, and every \
         window call after it is made with the state already gone and the lock let go — \
         which is what lets a window procedure re-entered by one of them find no pin and \
         end nothing twice"
    );
}

/// `PinWindow` adapter over `RecordedPinWindow` that records `pin_state().is_up()` on the four re-entrant calls (`release_capture`, `set_focusable`, `set_focus`, `set_foreground`), standing in for the window proc they re-enter.
struct LookingWindow {
    inner: RecordedPinWindow,
    /// `pin_state().is_up()` at each recorded call, in call order.
    looked: Mutex<Vec<bool>>,
}

impl LookingWindow {
    fn new() -> Self {
        Self {
            inner: RecordedPinWindow::new(0x1000),
            looked: Mutex::new(Vec::new()),
        }
    }

    /// Clone of the per-call `pin_state().is_up()` samples; empty on poisoned lock.
    fn looked(&self) -> Vec<bool> {
        self.looked
            .lock()
            .map(|looked| looked.clone())
            .unwrap_or_default()
    }

    /// Push whether a pin is `Up` now (what `WM_CAPTURECHANGED`/`WM_ACTIVATE` handlers do on re-entry).
    fn looking(&self) {
        if let Ok(mut looked) = self.looked.lock() {
            looked.push(pin_state().is_some_and(|state| state.is_up()));
        }
    }
}

impl PinWindow for LookingWindow {
    fn hwnd(&self) -> isize {
        self.inner.hwnd()
    }

    fn foreground(&self) -> isize {
        self.inner.foreground()
    }

    fn pointer(&self) -> Option<(i32, i32)> {
        self.inner.pointer()
    }

    fn window_box(&self, hwnd: isize) -> Option<ScreenRegion> {
        self.inner.window_box(hwnd)
    }

    fn capture(&self, hwnd: isize) {
        self.inner.capture(hwnd)
    }

    fn release_capture(&self, hwnd: isize) {
        self.looking();
        self.inner.release_capture(hwnd);
    }

    fn set_focusable(&self, hwnd: isize, focusable: bool) {
        self.looking();
        self.inner.set_focusable(hwnd, focusable);
    }

    fn set_focus(&self, hwnd: isize) {
        self.looking();
        self.inner.set_focus(hwnd);
    }

    fn set_foreground(&self, hwnd: isize) {
        self.looking();
        self.inner.set_foreground(hwnd);
    }

    fn hide_pin_windows(&self) {
        self.inner.hide_pin_windows();
    }

    fn hide_pin_bubble(&self) {
        self.inner.hide_pin_bubble();
    }

    fn show_pin_bubble(&self, anchor: ScreenRegion) {
        self.inner.show_pin_bubble(anchor);
    }

    fn destroy_pin_bubble(&self) {
        self.inner.destroy_pin_bubble();
    }

    fn install_pin_surface(&self, box_: ScreenRegion) {
        self.inner.install_pin_surface(box_);
    }

    fn repaint(&self) {
        self.inner.repaint();
    }

    fn post(&self, hwnd: isize, message: u32) {
        self.inner.post(hwnd, message);
    }
}

/// `PIN_UP_HERE` (`pin_is_up`; `src/ui/preview_window/requests.rs::pinned`) matches `pin_state().is_up()` after `install` and after `end_pin` returns.
///
/// ORDER/INVARIANT: state is written before the flag at both ends — `install` sets `PinState::Up` then calls `publish_pin_up(true)` while holding the `PIN_STATE` guard; `end_pin` moves to `PinState::Ending` then calls `publish_pin_up(false)` after the claim-dependent window work. During `end_pin` the flag stays true until that publish, so `pinned()` gates hovers across the whole teardown. Lock-free callers (`show_preview`/`hide_preview` early-return on `pinned()`) cannot take `PIN_STATE`; a flag written ahead of the state would gate previews on a phase the held state does not have. `publish_pin_up` also writes the seam copy `crate::app::seam::PIN_UP` (tray/Explorer hook).
#[test]
fn the_published_flag_and_the_state_never_disagree() {
    let _room = the_room_to_itself();

    install(a_pin());
    assert!(pin_is_up(), "installed: a pin is published as up");
    assert_eq!(
        pin_is_up(),
        pin_state().is_some_and(|state| state.is_up()),
        "and the state agrees"
    );

    end_pin(Reason::Closed, &RecordedPinWindow::new(0x1000));
    assert!(!pin_is_up(), "ended: and as down");
    assert_eq!(
        pin_is_up(),
        pin_state().is_some_and(|state| state.is_up()),
        "and the state agrees"
    );
}

/// Swap over a standing pin (`install` while `PinState::Up`): same window, new file; command queue carries over, keyboard claim does not.
///
/// CONTRACT (`src/ui/preview_window/pin_window.rs::install`): old `PinUp::commands` moves by `std::mem::take` (caption presses belong to the same window); `walk` carries only when `pin_navigation::same_folder`; `keyboard: None` — the claim was the old file's and no press has asked for the new one. Window-level state (`restore`, `chrome`, `volume`, `overlay`/`hides_chrome`, `bound`, `collapsed`) is snapshot by the caller before take-up (`src/ui/preview_window/pin_install.rs::take_up_pinned_window_with_facts`).
#[test]
fn a_pin_taken_up_over_another_one_keeps_the_window_s_own_queue_and_drops_its_claim() {
    let _room = the_room_to_itself();

    a_pin_holding_the_keyboard(0x2000);
    install(a_pin());

    assert!(pin_is_up(), "the swap is a pin up like any other");
    assert_eq!(
        take_pin_commands(),
        vec![PinCommand::Next],
        "the command the caption had left is a press on this window, and this window is \
         still here"
    );
    assert_eq!(
        keyboard(),
        None,
        "but the keyboard claim is not carried: it was the old file's, and the new pin has \
         pressed nothing"
    );

    stand_pin(None);
}

/// `ask_pin` -> `PinUp::commands` -> `take_pin_commands` round-trips the sampled `PinCommand` variants in ask order.
///
/// Covers `Previous`, `Next`, `Minimize`, `Maximize`, `Close`, `Restore`, `TogglePlayback`; all cross `PIN_STATE` in `PinUp::commands` (`VecDeque`: `push_back` on ask, `drain(..)` on take). A variant never drained would be a press the loop never answers.
#[test]
fn every_command_a_caption_asks_for_comes_back_to_the_loop() {
    let _room = the_room_to_itself();

    install(a_pin());
    for command in [
        PinCommand::Previous,
        PinCommand::Next,
        PinCommand::Minimize,
        PinCommand::Maximize,
        PinCommand::Close,
        PinCommand::Restore,
        PinCommand::TogglePlayback,
    ] {
        ask_pin(command);
        assert_eq!(
            take_pin_commands(),
            vec![command],
            "{command:?} does not survive being left for the loop"
        );
    }

    // Two asks are two commands in ask order. WHY `VecDeque`, not a slot: a double-click on `Next`
    // delivers two `WM_LBUTTONUP`s inside the system double-click time and a slot dropped the first
    // (one file walked where two were asked for).
    ask_pin(PinCommand::Previous);
    ask_pin(PinCommand::Next);
    assert_eq!(
        take_pin_commands(),
        vec![PinCommand::Previous, PinCommand::Next],
        "both are there, in the order they were asked for"
    );
    assert!(take_pin_commands().is_empty(), "a command is taken once");

    stand_pin(None);
}

/// `PinUp::commands` is bounded to `PIN_COMMANDS_MAX` (16): `ask_pin` drops the oldest (`pop_front`) before `push_back` when full.
///
/// CONTRACT: overflow drops the front so the latest asks survive; a hand drumming on a caption button cannot grow the queue without end. Test drains after `PIN_COMMANDS_MAX + 4` asks and asserts `PIN_COMMANDS_MAX` entries.
#[test]
fn a_command_queue_drops_the_oldest_rather_than_growing_without_end() {
    let _room = the_room_to_itself();

    install(a_pin());
    for _ in 0..(PIN_COMMANDS_MAX + 4) {
        ask_pin(PinCommand::Next);
    }

    let drained = take_pin_commands();

    assert_eq!(
        drained.len(),
        PIN_COMMANDS_MAX,
        "the queue is bounded, however many asks are made of it"
    );

    stand_pin(None);
}

/// A claimed keyboard with a recorded `behind` is handed back by `hand_keyboard_back`: `SetFocus(0)`, `SetFocusable { false }`, `SetForeground`.
///
/// ORDER: loop road `ReleaseCapture` -> state moves out -> `hand_keyboard_back` outside the lock (`SetFocus`, `SetFocusable { false }`, `SetForeground`) -> `HidePinBubble`, `DestroyPinBubble`. `SetFocus(0)` drops the pin's focus; `SetForeground` targets `the_window_behind(behind, hwnd)` (dead/own handle -> `front_ordinary_window(hwnd)`, `0` when none). Dropping focus without re-asking the recorded window leaves Windows to pick the next activation, not reliably the window that was in front.
#[test]
fn the_keyboard_goes_back_to_the_window_it_came_from() {
    let _room = the_room_to_itself();

    install(a_pin());
    take_keyboard(0x2000, true);
    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);
    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::ReleaseCapture,
            PinWindowCall::SetFocus,
            PinWindowCall::SetFocusable { focusable: false },
            PinWindowCall::SetForeground,
            PinWindowCall::HidePinBubble,
            PinWindowCall::DestroyPinBubble,
        ],
        "the window behind is put back in front, so a keyboard handed back lands where it \
         came from"
    );
}

/// `behind == 0` (no foreground window was recorded at take-up) hands back nothing: `hand_keyboard_back` skips `the_window_behind` and calls no `SetForeground`.
///
/// `PinKeyboard::behind` is raw `GetForegroundWindow()` from `pin_take_focus`/`pin_take_the_caret` (`src/ui/preview_window/pin_model.rs`), `0` when none was in front. Test asserts no `PinWindowCall::SetForeground` in the loop road's calls.
#[test]
fn a_pin_that_took_the_keyboard_from_nothing_hands_it_back_to_nothing() {
    let _room = the_room_to_itself();

    install(a_pin());
    take_keyboard(0, true);
    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);

    assert!(
        window
            .calls()
            .iter()
            .all(|call| !matches!(call, PinWindowCall::SetForeground)),
        "there is no window behind a pin that took the keyboard from nothing"
    );
}

/// Claim-less pin (`keyboard: None`): `end_pin`'s `None` arm calls only `make_the_window_unfocusable_again` (`SetFocusable { false }`) — no `hand_keyboard_back`, no `SetFocus`, no `SetForeground`.
///
/// WHY the style write: take-up makes the preview window activatable (`pin_set_focusable(hwnd, true)` after `install`, `src/ui/preview_window/pin_install.rs::take_up_a_cold_pin` / `event_loop.rs`), and a refused press also clears `WS_EX_NOACTIVATE` before asking (`pin_take_focus`). A claim-less pin must not go down focusable while hidden: the `WS_EX_TOOLWINDOW | WS_EX_TOPMOST` popup can then take the caret via alt-tab, `SetForegroundWindow` from elsewhere, or a click on its area.
#[test]
fn a_pin_with_nothing_on_the_keyboard_owes_nobody_a_handover() {
    let _room = the_room_to_itself();

    install(a_pin());
    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);

    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::ReleaseCapture,
            PinWindowCall::SetFocusable { focusable: false },
            PinWindowCall::HidePinBubble,
            PinWindowCall::DestroyPinBubble,
        ],
        "the focus is not touched, because there was never a claim on it to give up — but the \
         style goes back, because a pin the hand never pressed never took it off and must not \
         leave it off"
    );
}

/// Both claim-less roads (`keyboard: None`) restore `WS_EX_NOACTIVATE` on every exit reason, at the point `hand_keyboard_back` would have run.
///
/// WHY: the style was restored only inside `hand_keyboard_back` (a claim), so a pin the hand never pressed — or whose press Windows refused (`take_keyboard(behind, false)` writes no claim) — went down focusable while showing nothing; `end_pin`'s `None` arm calls `make_the_window_unfocusable_again`.
///
/// Expected call lists: `PinExit::Loop` = `ReleaseCapture`, `SetFocusable { false }`, `HidePinBubble`, `DestroyPinBubble`; `PinExit::Watchdog` = `SetFocusable { false }`, `Post(WM_PIN_RELEASE_POINTER)`. Asserts the full list for every `Reason`, for both a never-pressed pin and a refused press.
#[test]
fn a_road_out_of_a_pin_holding_no_keyboard_still_puts_the_style_back() {
    let _room = the_room_to_itself();

    for reason in EVERY_REASON {
        // Ordinary claim-less pin: never pressed, `keyboard: None`, so the `Some(keyboard)` hand-back arm is skipped.
        install(a_pin());
        assert!(!pin_holds_a_keyboard(), "{reason:?}: a pin nobody pressed");

        let mut expected = Vec::new();
        if reason.exit() == PinExit::Loop {
            expected.push(PinWindowCall::ReleaseCapture);
        }
        expected.push(PinWindowCall::SetFocusable { focusable: false });
        if reason.exit() == PinExit::Loop {
            expected.push(PinWindowCall::HidePinBubble);
            expected.push(PinWindowCall::DestroyPinBubble);
        } else {
            expected.push(PinWindowCall::Post(WM_PIN_RELEASE_POINTER));
        }

        let window = RecordedPinWindow::new(0x1000);
        end_pin(reason, &window);
        assert_eq!(
            window.calls(),
            expected,
            "{reason:?}: the style goes back where the handover would have gone, and nothing \
             else is asked of a pin that took nothing"
        );

        // Other claim-less road: `take_keyboard(behind, false)` returns early and writes no claim, so end takes the same `None` arm.
        install(a_pin());
        take_keyboard(0x2000, false);
        assert!(!pin_holds_a_keyboard(), "{reason:?}: a refused press");

        let refused = RecordedPinWindow::new(0x1000);
        end_pin(reason, &refused);
        assert_eq!(
            refused.calls(),
            expected,
            "{reason:?}: and a press Windows refused is the same road as never pressing at all"
        );
    }
}

/// `release_keyboard` clears `PinUp::keyboard`; ending the pin drops it with `PinUp` (`PinState::Ending` has no keyboard field).
///
/// `WM_ACTIVATE` `WA_INACTIVE` -> `pin_model::pin_release_focus` -> `release_keyboard`: another window holds the keyboard, so no hand-back and the claim goes. INVARIANT: claim and `behind` are one `Option<PinKeyboard>`, never a separate bit and handle that can disagree.
#[test]
fn the_note_that_the_keyboard_was_taken_is_dropped_with_the_focus() {
    let _room = the_room_to_itself();

    install(a_pin());
    take_keyboard(0x2000, true);
    release_keyboard();
    assert_eq!(keyboard(), None, "losing the focus drops the claim with it");

    a_pin_holding_the_keyboard(0x2000);
    end_pin(Reason::Closed, &RecordedPinWindow::new(0x1000));
    assert_eq!(keyboard(), None, "a pin that is over holds no keyboard");
}

/// `take_keyboard(behind, false)` (Windows refused focus) writes no claim, and a claim-less pin's end asks nothing of the foreground or focus while still restoring the style.
///
/// CONTRACT: `take_keyboard` writes `PinKeyboard { behind }` only when `arrived == true`; callers pass `pin_is_focused()` (`GetFocus() == pinned_window()`), never the ask — the foreground lock refuses routine `SetForegroundWindow`/`SetFocus` asks. Writing the claim on the ask left a phantom claim and a stale `behind`; `hand_keyboard_back` then asked that window for the foreground, stealing focus from wherever the user moved on.
///
/// GOTCHA: `pin_take_focus` clears `WS_EX_NOACTIVATE` (`set_focusable(true)`) before asking, so a refused press leaves the window focusable with no claim; `end_pin`'s `None` arm restores it (`make_the_window_unfocusable_again`).
#[test]
fn a_press_the_windows_refused_leaves_no_claim_to_hand_over() {
    let _room = the_room_to_itself();

    install(a_pin());
    take_keyboard(0x2000, false);
    assert_eq!(
        keyboard(),
        None,
        "a keyboard that never arrived is not one to hold a note of a window for"
    );

    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);
    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::ReleaseCapture,
            PinWindowCall::SetFocusable { focusable: false },
            PinWindowCall::HidePinBubble,
            PinWindowCall::DestroyPinBubble,
        ],
        "and a pin with no claim asks the window the user left for nothing — not the \
         foreground, and not the focus — while still putting the style it took off back"
    );
}

/// `Reason::exit`: every reason maps to `PinExit::Loop` except `Reason::Hung` -> `PinExit::Watchdog` (`src/ui/preview_window/pin_window.rs::Reason::exit`).
#[test]
fn every_reason_is_the_loop_s_own_tick_except_the_watchdog_s() {
    for (reason, exit) in [
        (Reason::Closed, PinExit::Loop),
        (Reason::Asked, PinExit::Loop),
        (Reason::SwitchedOff, PinExit::Loop),
        (Reason::MediaGone, PinExit::Loop),
        (Reason::Hung, PinExit::Watchdog),
    ] {
        assert_eq!(reason.exit(), exit, "{reason:?} is {exit:?}'s road");
    }
}

/// A second `end_pin` on an already-ended pin does no state or window work: `PinState::end` returns `was_up: false`, `keyboard: None`, and records `Ending(reason)` again.
///
/// Test ends the same pin twice with `Reason::Hung` (watchdog road): the first tears down and hands the keyboard back; the second has `was_up == false` (no hand-back/style/foreground) and only the watchdog arm's `Post(WM_PIN_RELEASE_POINTER)` (`hwnd != 0`). `keyboard()` is `None` either way. Racing the watchdog's `Hung` against the loop's own end road is the production case (`PinState::end` note).
#[test]
fn two_roads_racing_on_one_pin_end_it_once() {
    let _room = the_room_to_itself();

    a_pin_holding_the_keyboard(0x2000);
    end_pin(Reason::Hung, &RecordedPinWindow::new(0x1000));

    let second = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Hung, &second);

    assert_eq!(keyboard(), None, "the pin is over either way");
    assert_eq!(
        second.calls(),
        vec![PinWindowCall::Post(WM_PIN_RELEASE_POINTER)],
        "and the second road is told nothing about a window that is already gone, because \
         the pointer release it asks for is a request and there is nothing to release"
    );
}

/// Every `Reason` runs the same `end_pin` teardown: pin down (`!pin_is_up`), keyboard claim cleared, command queue drained, `PinState::Ending(reason)` recorded.
///
/// Asserts the whole held state, not a sample: one teardown list (`end_pin`) for every exit is what stops a road from partly clearing the pin and leaving a keyboard claim or queued command for the next pin (the watchdog's former hand-written copy did).
#[test]
fn every_reason_reaches_the_same_teardown() {
    let _room = the_room_to_itself();

    for reason in EVERY_REASON {
        a_pin_holding_the_keyboard(0x2000);
        end_pin(reason, &RecordedPinWindow::new(0x1000));

        assert!(!pin_is_up(), "{reason:?}: the pin is over");
        assert_eq!(
            keyboard(),
            None,
            "{reason:?}: the keyboard went with it, so there is nothing for a later pin to \
             inherit and nothing for a reader to find"
        );
        assert!(
            take_pin_commands().is_empty(),
            "{reason:?}: so did the queue — a command left behind is a command about a window \
             that is gone, fired against whatever pin comes next"
        );
        assert_eq!(
            why(),
            Some(reason),
            "{reason:?}: and the end says which end it was, which is the whole of what a \
             reason handed to a teardown is for"
        );
    }
}

/// `the_window_behind` never hands the keyboard to a dead handle (`!IsWindow`) or a window of this app's own (`a_window_of_ours`: this process, current player, or any recorded player).
///
/// WHY: the pin records `behind` at take-up; a step begins a player between take-up and close, so a recorded player can be an outgoing process by hand-back time. `SetForegroundWindow` to a dead/own window is refused and leaves the foreground on a window of this app's own — it publishes no pin, answers no pointer and hovers nothing until the user clicks the listing; meanwhile the low-level keyboard hook compares the foreground with the pin's published handles (`src/shell/key_input.rs::pin_owns_caret`) and sees a player window, so a `Space` in the listing toggled the standing pin.
///
/// Test: dead `0x2000` is not a hand-back target; a live `STATIC` window of this process is rejected; every non-zero target is `IsWindow` and `!a_window_of_ours`.
#[test]
fn the_keyboard_is_never_handed_to_a_window_that_is_gone_or_one_of_ours() {
    let _room = the_room_to_itself();

    // Dead recorded handle (the player recorded in front, gone by close): must not be the hand-back target; `the_window_behind` falls back to `front_ordinary_window` or 0.
    install(a_pin());
    take_keyboard(0x2000, true);
    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);
    assert!(
        !window.handed_the_keyboard_to().contains(&0x2000),
        "a window that is not a window is not where the keyboard goes: {:#x?}",
        window.handed_the_keyboard_to()
    );

    // Live window of this process (`STATIC` popup): one of ours by process, rejected by `a_window_of_ours` however alive.
    let ours = a_window_of_this_processs_own();

    install(a_pin());
    take_keyboard(ours.0 as isize, true);
    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);
    let handed = window.handed_the_keyboard_to();
    assert!(
        !handed.contains(&(ours.0 as isize)),
        "a window of this app's own is not where the keyboard goes: {handed:#x?}"
    );
    assert!(
        handed.iter().all(|target| {
            let target = HWND(*target as *mut _);
            (unsafe { IsWindow(target).as_bool() }) && !pin_lifecycle::a_window_of_ours(target)
        }),
        "and what it is handed to is a window that can still take it and is nobody's of ours: \
         {handed:#x?}"
    );

    // SAFETY: `ours` is this test's own `STATIC` popup; `DestroyWindow` is called once on it.
    unsafe { DestroyWindow(ours) }.expect("the window goes");
}

/// A recorded handle that is live, not the pin (`ours`), and not of this app is returned unchanged by `the_window_behind`.
///
/// Ordinary road: `GetShellWindow()` stands in for a foreign always-live window; `hand_keyboard_back` calls `SetForeground` with exactly that handle. `the_window_behind`'s fallback (`front_ordinary_window`) applies only when the recorded handle is invalid, equal to the pin hwnd, of ours, or gone.
#[test]
fn the_keyboard_goes_back_to_the_listing_it_came_from() {
    let _room = the_room_to_itself();

    // Shell window (`GetShellWindow`): foreign and always live, so a close with a live window behind is exercised without starting a player of this app.
    let shell = unsafe { GetShellWindow() };
    assert!(
        unsafe { IsWindow(shell) }.as_bool(),
        "the desktop's own window"
    );
    assert!(
        !pin_lifecycle::a_window_of_ours(shell),
        "which is not a window of this app's"
    );

    install(a_pin());
    take_keyboard(shell.0 as isize, true);
    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);

    assert_eq!(
        window.handed_the_keyboard_to(),
        vec![shell.0 as isize],
        "the window the pin took the keyboard from is the window it gives it back to"
    );
}

/// `the_window_behind(recorded, ours)` keeps `recorded` only when valid, `!= ours`, `!a_window_of_ours`, and `IsWindow`; otherwise it falls back to `front_ordinary_window(ours)` (`0` when none).
///
/// Rejections tested: `0` (nothing recorded), a live `STATIC` window of this process (`a_window_of_ours`), and `0x2000` (dead handle). A foreign live window (`GetShellWindow`) is kept unchanged. Non-zero answers are checked `IsWindow` and `!a_window_of_ours`.
#[test]
fn a_keyboard_belongs_to_a_window_that_is_there_and_is_not_ours() {
    let _room = the_room_to_itself();

    let ours = a_window_of_this_processs_own();
    let shell = unsafe { GetShellWindow() };
    let answers = [
        pin_lifecycle::the_window_behind(0, ours.0 as isize),
        pin_lifecycle::the_window_behind(ours.0 as isize, 0),
        pin_lifecycle::the_window_behind(0x2000, 0),
    ];

    assert_ne!(
        answers[1], ours.0 as isize,
        "a window of this app's own is looked through rather than given the keyboard"
    );
    assert_ne!(
        answers[2], 0x2000,
        "a handle that is not a window is not a window the keyboard goes to"
    );
    for answer in answers {
        if answer != 0 {
            let answer = HWND(answer as *mut _);
            assert!(
                unsafe { IsWindow(answer).as_bool() },
                "what the keyboard is given is a window that is there: {answer:?}"
            );
            assert!(
                !pin_lifecycle::a_window_of_ours(answer),
                "and one that is nobody's of ours: {answer:?}"
            );
        }
    }

    assert_eq!(
        pin_lifecycle::the_window_behind(shell.0 as isize, 0),
        shell.0 as isize,
        "a window of somebody else's that is still there is kept exactly as it was"
    );

    // SAFETY: `ours` is this test's own `STATIC` popup; `DestroyWindow` is called once on it.
    unsafe { DestroyWindow(ours) }.expect("the window goes");
}

/// A close with `keyboard: None` still gives back a foreground that is a window of this app's own (`give_back_a_foreground_that_is_ours`).
///
/// WHY: a step begins a player whose window is created activated, deactivating the pin (`WM_ACTIVATE` -> `pin_release_focus` -> `release_keyboard`) and dropping the claim; the hand-back (`give_the_foreground_back_from` -> `a_hand_back_goes_to`) asks for the standing pin (else the recorded window), a window of this app's own. Closing then holds no claim yet has a window of this app's own in front: without this arm the window goes down with the foreground on it and nothing hovers until the user clicks the listing.
///
/// CONTRACT: acts only when `window.foreground()` is a window of ours (`a_window_of_ours`); `SetForeground` goes to `the_window_behind(front, hwnd)` only when non-zero and `!= front`. A foreign foreground (`GetShellWindow`) is left alone. Where the desktop has no ordinary window behind (`front_ordinary_window` skips `Progman`/`WorkerW` and `foreground_is_ours` windows), there is no target; the assertion accepts empty and requires no target of ours.
#[test]
fn a_close_with_no_claim_hands_back_a_foreground_that_is_one_of_ours() {
    let _room = the_room_to_itself();

    // `ours` stands in for the window a step's hand-back leaves in front: a window of this process (`a_window_of_ours`). No press follows, so `keyboard` is `None`; the close takes the claim-less arm.
    let ours = a_window_of_this_processs_own();
    let behind = pin_lifecycle::the_window_behind(ours.0 as isize, 0x1000);

    install(a_pin());
    let window = RecordedPinWindow::new(0x1000).with_the_window_in_front(ours.0 as isize);
    end_pin(Reason::Closed, &window);

    assert_eq!(
        window.handed_the_keyboard_to(),
        if behind == 0 {
            Vec::new()
        } else {
            vec![behind]
        },
        "a close holding no claim still gives back a foreground that is one of ours, to the \
         window a hand-back would give it to"
    );
    assert!(
        window
            .handed_the_keyboard_to()
            .iter()
            .all(|handed| !pin_lifecycle::a_window_of_ours(HWND(*handed as *mut _))),
        "and never to a window of ours, which is the one it is taking down"
    );

    // Foreign window (`GetShellWindow`) in front: not ours, so the close leaves it where the user put it (no `SetForeground`).
    let shell = unsafe { GetShellWindow() };
    install(a_pin());
    let window = RecordedPinWindow::new(0x1000).with_the_window_in_front(shell.0 as isize);
    end_pin(Reason::Closed, &window);
    assert_eq!(
        window.handed_the_keyboard_to(),
        Vec::<isize>::new(),
        "a foreign window in front is left exactly where the user put it"
    );

    // SAFETY: `ours` is this test's own `STATIC` popup; `DestroyWindow` is called once on it.
    unsafe { DestroyWindow(ours) }.expect("the window goes");
}

/// `a_players_foreground_goes_to(front, player, before)`: `Some(behind)` only when `front == player` (and `player` valid); `None` when another window is in front or none is.
///
/// CONTRACT: `behind` is `a_foreground_to_give_back(before.0, player)`: the recorded window while `IsWindow` and not a recorded player (`holds_a_player` false) — this app's own pin/preview window is allowed, a step's outgoing player is rejected — else `front_ordinary_window(player)`; `None` when the result is invalid or `player` itself. Test checks the target `!= player`, is live (`IsWindow`), and its pid is not a recorded player.
#[test]
fn a_players_foreground_goes_only_where_the_player_took_it() {
    let _room = the_room_to_itself();

    let player = HWND(0x1234 as *mut _);
    let shell = unsafe { GetShellWindow() };

    // Launch record: `(window in front, when)`. Stood in rather than read from the desktop, which a test may not rearrange (`src/ui/preview_window/pin_lifecycle.rs::FOREGROUND_BEFORE_A_PLAYER`).
    let before = (shell.0 as isize, std::time::Instant::now());

    assert_eq!(
        pin_lifecycle::a_players_foreground_goes_to(shell, player, before),
        None,
        "a player that is not the window in front took no keyboard, so it gives none back"
    );
    assert_eq!(
        pin_lifecycle::a_players_foreground_goes_to(HWND::default(), player, before),
        None,
        "and no window in front at all is not a player that took one"
    );

    let given = pin_lifecycle::a_players_foreground_goes_to(player, player, before);
    assert!(
        given.is_none_or(|target| {
            let mut pid = 0u32;
            unsafe { GetWindowThreadProcessId(target, Some(&mut pid)) };
            target != player
                && !crate::app::engine_processes::holds_a_player(pid)
                && unsafe { IsWindow(target).as_bool() }
        }),
        "a player's window hands the foreground to a window that is not it, is still there, and \
         is not another player: {given:?}"
    );
}

/// A player's foreground hand-back is abandoned when the pin's launch record is older than `A_FRONT_REQUEST_IS_WANTED_FOR`; hovers keep it regardless.
///
/// `a_front_request_is_young_enough(asked, now)`: `now.saturating_duration_since(asked) < A_FRONT_REQUEST_IS_WANTED_FOR` (strict; equal is stale). `A_FRONT_REQUEST_IS_WANTED_FOR` = `VIDEO_START_WAIT_SECS` (10 s), the longest a player launch is waited for (`src/ui/preview_window/pin_film_host.rs::settle_pin_handover`).
///
/// WHY: a player's window stays styled for the whole film, so the hand-back road runs long after the launch that armed it; giving back a front that window took long after is the app undoing whatever the user did since (reported as a browser window failing to activate while the pointer was over the pin — a click answered by a window asked for on a much older launch).
#[test]
fn a_hand_back_that_nothing_is_coming_for_is_abandoned() {
    let asked = std::time::Instant::now();
    let window = HWND(0x2000 as *mut _);

    assert!(
        pin_lifecycle::a_front_request_is_young_enough(asked, asked),
        "a request asked for this moment is the one asking"
    );
    assert!(
        pin_lifecycle::a_front_request_is_young_enough(
            asked,
            asked + pin_lifecycle::A_FRONT_REQUEST_IS_WANTED_FOR
                - std::time::Duration::from_millis(1)
        ),
        "and one inside the wait this app gives a player is still its own"
    );
    assert!(
        !pin_lifecycle::a_front_request_is_young_enough(
            asked,
            asked + pin_lifecycle::A_FRONT_REQUEST_IS_WANTED_FOR
        ),
        "a request older than that wait is a request nothing is coming for"
    );

    // `the_hand_back_is_still_wanted(pinned, before, now)` = `!pinned || a_front_request_is_young_enough(before.1, now)`:
    // only a pin's hand-back is age-bound (a pin is the window the user works in); a hover's player keeps its
    // hand-back however long it took to appear (a hover is under the pointer and taken down by it).
    let before = (window.0 as isize, asked);
    let later = asked + pin_lifecycle::A_FRONT_REQUEST_IS_WANTED_FOR;
    assert!(
        !pin_lifecycle::the_hand_back_is_still_wanted(true, before, later),
        "a pin's front asked for on a launch older than the wait gives nothing back"
    );
    assert!(
        pin_lifecycle::the_hand_back_is_still_wanted(false, before, later),
        "a hover's player keeps the hand-back it has always had, however long it took to appear"
    );
    assert!(
        pin_lifecycle::the_hand_back_is_still_wanted(true, before, asked),
        "and a pin's own launch is its own ask while it is young"
    );
}

/// `collapsed` is a flag on `PinState::Up` (`PinnedPreview::collapsed`, `pin_is_collapsed`), not a state change: the pin is still `Up` and `end_pin` settles it identically.
///
/// Test installs a pin, takes the keyboard, queues `Close`, sets `collapsed = true`, then ends it: `!pin_is_up`, `keyboard() == None`, command queue drained, and `SetForeground` is still called because the staged pin holds a claim (`hand_keyboard_back`). (Real collapse hands the keyboard back first: `src/ui/preview_window/pin_bubble.rs::collapse_pin_to_at` -> `give_the_keyboard_back`.)
#[test]
fn a_collapsed_pin_is_still_a_pin_and_still_goes_down_the_same_way() {
    let _room = the_room_to_itself();

    install(a_pin());
    take_keyboard(0x2000, true);
    ask_pin(PinCommand::Close);
    if let Some(mut state) = pin_state() {
        if let Some(pin) = state.pin_mut() {
            pin.collapsed = true;
        }
    }

    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);

    assert!(!pin_is_up());
    assert_eq!(keyboard(), None);
    assert!(take_pin_commands().is_empty());
    assert!(
        window.calls().contains(&PinWindowCall::SetForeground),
        "a bubble does not hold the keyboard, so a pin collapsed with the caret on it still \
         has to hand it back"
    );
}

/// `end_pin`'s `PinExit::Loop` arm calls `hide_pin_bubble` + `destroy_pin_bubble` unconditionally; the ordinary take-down (`PreviewMessage::Hide`) does not touch the bubble.
///
/// WHY: a bubble whose pin state is gone would never be taken away; the next collapse re-creates it (`pin_bubble::pin_bubble_window`). `PinExit::Watchdog` cannot call on the stopped loop thread: it spawns the hide from the captured `PIN_BUBBLE_HWND`, and the caller's spawned `hide_pin_windows` also hides it.
#[test]
fn a_pin_whose_window_is_a_bubble_takes_the_bubble_with_it() {
    let _room = the_room_to_itself();

    install(a_pin());
    let window = RecordedPinWindow::new(0x1000);
    end_pin(Reason::Closed, &window);

    assert!(
        window.calls().contains(&PinWindowCall::HidePinBubble),
        "the bubble goes with the pin, on the road that owns the thread"
    );
}

/// `PinState::pin()` is `Some` only in `Up`; after end `PinState::Ending(reason)` keeps the reason and `pin()` is `None`. Test walks `Down` (no pin), `Up`, `Ending`.
#[test]
fn the_pin_s_own_state_is_readable_while_it_is_up_and_gone_once_it_is_over() {
    let _room = the_room_to_itself();

    assert!(
        pin_state().is_none_or(|state| state.pin().is_none()),
        "no pin to read at first"
    );

    install(a_pin());
    assert!(
        pin_state().is_some_and(|state| state.pin().is_some()),
        "a pin that is up has a window and a state of its own to read"
    );

    end_pin(Reason::Closed, &RecordedPinWindow::new(0x1000));
    assert!(
        pin_state().is_some_and(|state| state.pin().is_none()),
        "and a pin that is over has neither, which is the whole of what Ending means"
    );
}

/// `end_pin` sets `crate::app::seam::PIN_RESUMED` (one-shot): the Explorer hook reads it once per tick so the pinned file is a new hover due at once (`hook_session::reset_for_pin_resume`), not held back for the re-hover delay.
///
/// CONTRACT: `take_pin_resumed` clears on read (`seam::take_a_pin_flag`), so the second read is false; a stale `true` would make the hook treat the same file as newly hovered again.
#[test]
fn a_pin_s_end_is_published_to_the_hook_once() {
    let _room = the_room_to_itself();

    // `PIN_RESUMED` is process-wide across asked blocks; drain it first (another test may have left it set) so the assertion is about what this end publishes.
    take_pin_resumed();

    install(a_pin());
    end_pin(Reason::Closed, &RecordedPinWindow::new(0x1000));
    assert!(
        take_pin_resumed(),
        "a pin that is over is a hover the hook has not answered yet"
    );
    assert!(
        !take_pin_resumed(),
        "and it is said once, because the hook reads it once per tick and a second true \
         would be a file the pointer never left"
    );
}

/// A hand-off end publishes `PIN_RESUMED` and `PIN_HANDED_OFF`; a close publishes only `PIN_RESUMED`.
///
/// `note_pin_handed_off` sets `PIN_HANDED_OFF` (`src/ui/preview_window/pin_window.rs::note_pin_handed_off`); the hook reads both flags (`explorer_hook/main_loop.rs` -> `hook_session.rs::reset_for_pin_resume(handed_off, cursor_pos)`), where a hand-off suspends previews until user input while a close leaves the pointer on something new. Each flag is one-shot (cleared on read).
#[test]
fn a_handed_off_pin_s_end_is_published_as_a_hand_off() {
    let _room = the_room_to_itself();

    // Both flags are process-wide and written by other tests; drain both first so this test asserts only what its end publishes.
    take_pin_resumed();
    take_pin_handed_off();

    install(a_pin());
    note_pin_handed_off();
    end_pin(Reason::Asked, &RecordedPinWindow::new(0x1000));
    assert!(
        take_pin_resumed(),
        "a pin that is over is still a hover the hook has not answered"
    );
    assert!(
        take_pin_handed_off(),
        "and a pin whose file was handed off says so beside it"
    );
    assert!(!take_pin_handed_off(), "it is said once, as the resume is");

    // Close after a hand-off: `PIN_RESUMED` is set, `PIN_HANDED_OFF` is not — only `note_pin_handed_off` sets it.
    install(a_pin());
    end_pin(Reason::Closed, &RecordedPinWindow::new(0x1000));
    assert!(
        take_pin_resumed(),
        "a close is still the pointer on something new"
    );
    assert!(
        !take_pin_handed_off(),
        "and a close is not a hand-off to another program"
    );
}

/// `end_pin` withdraws every pin-published seam fact (`crate::app::seam`), because Explorer and mouse hooks read them lock-free.
///
/// Facts: `PIN_WINDOW_BOX`, `PIN_ZOOM_REGION`, `MODELS_BAND`, `PIN_PLAYLIST_BAND`, `pin_buttons`, `pin_key_owner`, topmost, follows, `PIN_BUBBLE_HWND`, `PIN_MENU_HWND`. A stale fact shadows the next pin or refuses input for the rest of the run: a detached viewer's stale `PIN_WINDOW_BOX` is a click refused (`crate::app::seam::preview_window_rect`). Test publishes each, ends the pin (`Reason::Closed`), and asserts each cleared.
#[test]
fn ending_a_pin_withdraws_its_published_facts() {
    let _room = the_room_to_itself();
    use std::sync::atomic::Ordering::Release;

    install(a_pin());
    let box_ = (10, 20, 300, 200);
    crate::app::seam::PIN_WINDOW_BOX.publish(Some(box_));
    crate::app::seam::PIN_ZOOM_REGION.publish(Some(box_));
    crate::app::seam::MODELS_BAND.publish(Some(box_));
    crate::app::seam::PIN_PLAYLIST_BAND.publish(Some(box_));
    crate::app::seam::publish_pin_buttons([Some((10, 20, 30, 40)); crate::app::seam::PIN_BUTTONS]);
    crate::app::seam::publish_pin_key_owner(0xAB00, 0xAB01);
    crate::app::seam::publish_pin_always_on_top(true);
    crate::app::seam::publish_the_pin_follows_the_listing(true);
    crate::app::seam::PIN_BUBBLE_HWND.store(0x1001, Release);
    crate::app::seam::PIN_MENU_HWND.store(0x1002, Release);

    assert!(
        crate::app::seam::the_pin_is_up(),
        "the pin stands before its end"
    );

    end_pin(Reason::Closed, &RecordedPinWindow::new(0x1000));

    assert!(!crate::app::seam::the_pin_is_up(), "the pin is down");
    assert_eq!(crate::app::seam::PIN_WINDOW_BOX.get(), None);
    assert_eq!(crate::app::seam::PIN_ZOOM_REGION.get(), None);
    assert_eq!(crate::app::seam::MODELS_BAND.get(), None);
    assert_eq!(crate::app::seam::PIN_PLAYLIST_BAND.get(), None);
    let facts = crate::app::seam::the_facts();
    assert_eq!(crate::app::seam::the_windows_of_the_pin(facts), (0, 0));
    assert!(!crate::app::seam::the_pin_stands_over_everything(facts));
    assert!(!crate::app::seam::the_pin_follows_the_listing());
    assert_eq!(
        crate::app::seam::PIN_BUBBLE_HWND.load(std::sync::atomic::Ordering::Acquire),
        0
    );
    assert_eq!(
        crate::app::seam::PIN_MENU_HWND.load(std::sync::atomic::Ordering::Acquire),
        0
    );

    // `pin_button_covers` consults only `the_pin_block()` (`PIN_UP` set), which the end just cleared: stand `PIN_UP` back up for one read to prove the button cells were cleared too, then restore it.
    crate::app::seam::PIN_UP.store(true, Release);
    assert!(!crate::app::seam::pin_button_covers((15, 25)));
    crate::app::seam::PIN_UP.store(false, Release);
}

/// Bubble lifecycle through `PinWindow` (`src/ui/preview_window/pin_bubble.rs::present_pin_bubble_on` / `teardown_pin_bubble_on`): `RecordedPinWindow::bubble_lifecycle()` `(created, destroyed, alive)` counts dead->alive on show and alive->dead on destroy; same-state repeats are idempotent.
#[test]
fn bubble_lifecycle_maintains_create_destroy_parity_through_pin_window() {
    let window = RecordedPinWindow::new(0x1000);
    let anchor = (100, 200, 148, 248);

    // Two shows: first increments created -> (1, 0, true); second reuses the live bubble -> still (1, 0, true).
    super::super::pin_bubble::present_pin_bubble_on(&window, anchor);
    super::super::pin_bubble::present_pin_bubble_on(&window, (200, 200, 248, 248));
    assert_eq!(window.bubble_lifecycle(), (1, 0, true));

    // Two teardowns: each records Hide+Destroy calls; lifecycle increments once, to (1, 1, false).
    super::super::pin_bubble::teardown_pin_bubble_on(&window);
    super::super::pin_bubble::teardown_pin_bubble_on(&window);
    assert_eq!(window.bubble_lifecycle(), (1, 1, false));

    assert_eq!(
        window.calls(),
        vec![
            PinWindowCall::ShowPinBubble(anchor),
            PinWindowCall::ShowPinBubble((200, 200, 248, 248)),
            PinWindowCall::HidePinBubble,
            PinWindowCall::DestroyPinBubble,
            PinWindowCall::HidePinBubble,
            PinWindowCall::DestroyPinBubble,
        ]
    );
}

/// Pin surface install/swap and film host lifecycle stay headless and balanced through `RecordedPinWindow`
/// (`src/ui/preview_window/pin_install.rs::install_pin_surface_on`), `RecordedFilmSurface`, and `FilmHostSession` (`src/ui/preview_window/film_surface.rs`).
#[test]
fn pin_install_swap_and_film_surface_lifecycle_stay_headless_and_balanced() {
    let _room = the_room_to_itself();
    let window = RecordedPinWindow::new(0x2000);
    let film = super::super::film_surface::RecordedFilmSurface::new();
    let mut session = super::super::film_surface::FilmHostSession::new();

    install(a_pin());
    let first_box = (50, 50, 850, 500);
    super::super::pin_install::install_pin_surface_on(&window, first_box);

    let host = session.attach(&film, None, true).expect("host attached");
    assert!(session.attach_source(&film, 0x9001, 101, (0, 0, 800, 450), None));

    // Media swap: reinstall the pin surface at `swap_box`, then resize the host and swap the film source.
    let swap_box = (50, 50, 1010, 590);
    super::super::pin_install::install_pin_surface_on(&window, swap_box);
    assert!(session.resize(&film, swap_box, (0, 0, 960, 540), None));
    assert!(session.swap_source(&film, 0x9002, 202, (0, 0, 960, 540), None));

    // Collapse to bubble (present), detach the film host, end the pin (loop arm hides/destroys the bubble), then teardown the bubble again (idempotent).
    super::super::pin_bubble::present_pin_bubble_on(&window, (960, 50, 1010, 80));
    session.detach(&film);
    end_pin(Reason::Closed, &window);
    super::super::pin_bubble::teardown_pin_bubble_on(&window);

    assert_ne!(host, 0);
    assert!(film.has_no_leaks());
    assert_eq!(film.host_counts(), (1, 1));
    assert_eq!(film.thumbnail_counts(), (2, 2));
    assert_eq!(window.bubble_lifecycle(), (1, 1, false));
    assert!(window
        .calls()
        .contains(&PinWindowCall::InstallPinSurface(first_box)));
    assert!(window
        .calls()
        .contains(&PinWindowCall::InstallPinSurface(swap_box)));
}
