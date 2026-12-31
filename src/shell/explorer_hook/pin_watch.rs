//! Pin-follow state the Explorer hook keeps while a preview is pinned, so the pin can be shown the
//! file the user picks next (`Pin Mode → Update Preview`; `update_pinned_preview` in
//! `src/ui/preview_window/requests.rs`).
//!
//! INVARIANT: separate from the hover side's state (`SuppressedHover`, `folder_change_time`,
//! `last_file` in `src/shell/explorer_hook/hook_session.rs`) and not shared with it — a pin is not
//! a hover. Nothing here is read unless a pin is up and `Update Preview` is on:
//! `src/shell/explorer_hook/main_loop.rs` calls `PinUpdateWatch::follow` only in the pinned
//! `update` branch. `PinUpdateWatch` writes no hover watch state, only itself, the shared
//! focus-probe clock and `ItemResolver` caches. The shown file is read back from the preview loop
//! (`crate::app::seam::PinnedPathReader` / `pinned_path`).

use super::*;

/// Root owner frame of the window a press landed in, as `isize` (`0` where `item_window_of` names no
/// window): the place a press that named no file puts the pin behind (`pin_press_was_not_a_pick`).
///
/// WHY the frame and not the foreground: the click's activation has not landed when the hook reads
/// the press, so the foreground is still the window the user came from
/// (`src/ui/preview_window/requests.rs::pin_press_was_not_a_pick`).
///
/// ORDER: `item_window_of(pointer.window)` (`frame` = `GA_ROOT`) -> `GetAncestor(GA_ROOTOWNER)`,
/// falling back to the frame when no owner; an owned popup (shell menu over rows) walks to its owning
/// frame, so a pin put behind a no-pick press goes behind the listing, not the popup.
fn press_frame(pointer: &PointerTick) -> isize {
    let Some(root) = item_window_of(pointer.window) else {
        return 0;
    };

    let root = HWND(root.frame as *mut _);
    let owner = unsafe { GetAncestor(root, GA_ROOTOWNER) };
    (if owner.is_invalid() { root } else { owner }).0 as isize
}

/// Per-pin follow state: watches what the user picks while a pin is up so the pin can be shown that
/// file (`Pin Mode → Update Preview`); read only while a pin is up and the setting is on.
///
/// INVARIANT: no hover state (`HookSession` latch, folder-change gate, hover "about" file) is read
/// or written here; what the pin does with an offer is the preview loop's business, and the shown
/// file is read back from there (`pinned_path`). `ItemResolver` caches (`forget_item`,
/// `forget_window_views`) are the only shared state `follow` drops.
///
/// INVARIANT: a listing changing (folder, tab, window move) is not a file being picked. The three
/// baselines (`place` keyboard item, `pending.place` held click, `sel_place` listing selection) carry
/// that distinction: a place tells a move from a landing (an item a fresh listing puts under an
/// unmoved hand is drawn where the click landed), and a witness (a key walk, or a click standing as
/// one) tells a landing from a pick.
///
/// CONTRACT: where the shell describes no place (`None`), the keyboard's `place` is cleared and
/// `note_place(None)` returns `false` (the item moved; the only place in hand is the one it moved out
/// of); the selection read returns early on `click_place == None` leaving `sel_place`/`sel_selected`
/// as they were, and a `None` selection is a miss that keeps the baseline (see
/// `PinUpdateWatch::note_place`, `note_selection`, `follow_selection`).
#[derive(Default)]
pub(super) struct PinUpdateWatch {
    /// The file the pin was last seen showing; a change from `None` is a take-up (reset), from `Some`
    /// a swap (`PinUpdateWatch::note_shown`).
    pub(super) showing: Option<PathBuf>,
    /// Pointer point read on the previous tick (`None` on the first tick, after a swap, or after
    /// `note_pin_box` clears it on a pin move); `moved` measures whether the hand has moved since.
    pub(super) pointer: Option<POINT>,
    /// Window under the pointer read on the previous tick (`None` on the first tick or after a
    /// swap). With `current_is_chrome`/`previous_was_chrome`, `window_is_gone` and
    /// `press_is_on_the_pins_menu` it judges a press aimed at a destroyed window or menu/flyout chrome
    /// (see `press_is_a_listing`).
    pub(super) window: Option<HWND>,
    /// Pin window box `(left, top, right, bottom)` read on the previous tick (`None` on the first tick
    /// or after a swap). `note_pin_box` guards its first reading (`known`), so `the_pin_window_moved`
    /// reports only a real move: a pin moved under an unmoved hand is not the window the pointer
    /// readings were taken against, and a moved box drops them and refuses the tick's press.
    pub(super) pin_box: Option<(i32, i32, i32, i32)>,
    /// Set to `Instant::now()` on every `moved` tick (including a watch's first tick); a hover is due
    /// once `elapsed() >= hover_delay_ms`; cleared on a swap or pin move.
    pub(super) settled_at: Option<Instant>,
    /// Whether the current rest has been answered (`a_rest_is_a_hover(on_hover, arrived, probed,
    /// settled)` checks `!probed`): set by `pick || (hovered && over_explorer)` in `follow` and by a
    /// pin-button/pin-menu press; cleared when the hand moves, the pin moves, or the pin swaps.
    pub(super) probed: bool,
    /// Whether the hand has moved since the watch began (a watch's first tick does not count); a
    /// pointer parked on another file while the pin goes up has not hovered anything. Kept on swap,
    /// reset on take-up.
    pub(super) arrived: bool,
    /// Item the keyboard was last seen on (`FocusedItemKey`: name + screen rect); the first item is a
    /// baseline, not a pick. Kept on swap, reset on take-up.
    pub(super) focused: Option<FocusedItemKey>,
    /// Whether the foreground listing has an item of its file view focused, as the focus probe read
    /// it (`src/shell/explorer_hook/focus_items.rs::the_file_view_holds_the_keyboard`) or set by a
    /// press landing on a UIA item; cleared when `explorer_foreground` is false. Read only through
    /// `PinUpdateWatch::listing_item_focused` for `Pin Mode → Shortcuts → In-Focus Only`
    /// (`crate::app::seam::PIN_LISTING_ITEM_FOCUSED`).
    pub(super) focused_listing_item: bool,
    /// Whether a press landed on no item of the listing's file view (toolbar, navigation pane, address
    /// bar, search box, title bar, empty view, our window, another program); hides
    /// `focused_listing_item` until cleared by a UIA item at the press point, a new/changed focused
    /// item from the probe, or `!explorer_foreground`. Read only by `listing_item_focused`.
    pub(super) press_on_no_item: bool,
    /// Keyboard item's place baseline (`HoverLocation`): `note_place` measures a landing against it;
    /// `None` clears it.
    pub(super) place: Option<HoverLocation>,
    /// When a key walking the listing was last seen (`FocusMoveInput::walked_by_key`), or `None`
    /// after `note_focus_move` cleared it on `moved_otherwise || clicked`. A time rather than a flag
    /// so a witness expires (`KEYBOARD_FOCUS_INPUT_GRACE_MS` via `focus_moved_by_key`); only keys
    /// that walk the selection stamp it, so an arrow before an Enter is not Enter's witness. Kept on
    /// swap, reset on take-up.
    pub(super) walk_at: Option<Instant>,
    /// Held click (`PendingClick`): set when a pick resolves nothing, re-armed/kept by `answer_click`
    /// when a fresh `clicked` lands on the shown file; cleared when a non-shown file resolves, a pin
    /// button/menu is pressed, the pin moves/swaps, or the retry releases it.
    pub(super) pending: Option<PendingClick>,
    /// Listing selection baseline (`HoverLocation`): `note_selection` measures a pick against it;
    /// updated only by `follow_selection` (`!on_hover`) and the wheel rebaseline; cleared on a
    /// wheel-advanced rebaseline (`selection_witness`) or take-up; kept on swap.
    pub(super) sel_place: Option<HoverLocation>,
    /// File the view's own selection pattern last reported in `sel_place`
    /// (`selected_file_in_view`), whoever has the keyboard; reset to the reported selection on a
    /// new/changed-listing baseline, kept across a miss, cleared on wheel rebaseline or take-up.
    pub(super) sel_selected: Option<PathBuf>,
    /// Last `src/app/seam.rs::last_keyboard_action` ticket the selection read saw (`None` until the
    /// first selection read); a change is the `Keyboard` witness (`selection_witness_due`). Kept on
    /// swap, reset on take-up.
    pub(super) sel_keyboard_ticket: Option<u64>,
    /// Last `src/app/seam.rs::selection_event_ticket` ticket the selection read saw (`None` until the
    /// first selection read); bumped by
    /// `src/shell/explorer_hook/selection_events.rs::listing_selection_changed` after the shell
    /// applies a selection/focus change; a change is the `SelectionEvent` witness.
    pub(super) sel_event_ticket: Option<u64>,
    /// Last `src/app/seam.rs::wheel_ticks_seen` count the selection read saw (`None` until the first
    /// selection read). A wheel advance with no click/key/selection-event witness means the list moved
    /// under a parked hand (no pick) and sets `sel_needs_rebaseline`.
    pub(super) sel_wheel_ticket: Option<u64>,
    /// Set by `selection_witness` when `sel_wheel_ticket` advanced and no witness was due; the next
    /// due witness clears `sel_place`/`sel_selected` first (non-click witnesses then baseline rather
    /// than offer a stale pre-scroll change).
    pub(super) sel_needs_rebaseline: bool,
    /// Last press `(point, Instant)` booked by `press_is_a_pick` (only when the pick expression
    /// reaches it: raw click, not on pin chrome or inside the pin box); a later press at the same
    /// spot within `double_click_ms()` and not moved (> threshold px) is the same gesture, not a
    /// pick. One record because either half alone decides nothing: a spot with no clock is never
    /// past (every press there reads as one gesture), a clock with no spot cannot tell a moved hand.
    /// Kept on a pin move, reset on swap/take-up.
    pub(super) press_point: Option<(POINT, Instant)>,
}

/// What a tick's selection read is owed: decided by `selection_witness_due`, spent by
/// `PinUpdateWatch::selection_witness`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum SelectionWitness {
    /// The tick's `pick` (a click that passed the pick rule, not raw `clicked`): offer the reported
    /// selection as that click's pick.
    Click,
    /// A keyboard-walk ticket advanced since the last selection read
    /// (`src/app/seam.rs::last_keyboard_action`): offer a changed selection.
    Keyboard,
    /// A listing selection/focus event arrived since the last selection read
    /// (`src/app/seam.rs::selection_event_ticket`,
    /// `src/shell/explorer_hook/selection_events.rs::listing_selection_changed`): offer a changed
    /// selection.
    SelectionEvent,
}

/// A held click: the press point, its clock, and (when the shell described one) the place it was
/// made in. `place` is optional: `None` leaves the click to its own point lookup and makes
/// `click_place_changed`/`click_picked_item` false rather than guess a listing.
pub(super) struct PendingClick {
    /// Hold clock (`Instant`): `now` of the tick that created the hold, or of the fresh click that
    /// re-armed it on the shown file (`answer_click`); retries leave it untouched. Expires when
    /// `now - at > PIN_CLICK_RETRY_MS` (strict, 500 ms).
    pub(super) at: Instant,
    /// Press point (screen px): `moved` compares the current pointer against it (> threshold px),
    /// `click_picked_item` tests it in the focused item's box (`point_in_box`, exclusive
    /// right/bottom). The retry looks up the current tick's pointer, not this point.
    pub(super) point: POINT,
    /// Place the click was made in (`click_place` at press time), or `None` when the view answered
    /// no place fact; a fresh click on the shown file carries the previous `place` forward
    /// (`answer_click`), never re-reads it.
    pub(super) place: Option<HoverLocation>,
}

impl PinUpdateWatch {
    /// Whether the foreground listing has an item of its file view focused (`focused_listing_item &&
    /// !press_on_no_item`): the `In-Focus Only` half of the pin shortcut's reach, published by the
    /// hook as `crate::app::seam::PIN_LISTING_ITEM_FOCUSED` and consumed by
    /// `src/ui/preview_window/pin_lifecycle.rs::shortcut_reaches_the_pin`.
    pub(super) fn listing_item_focused(&self) -> bool {
        self.focused_listing_item && !self.press_on_no_item
    }

    /// Follow a pin for one tick: offer a picked file to the pin and keep the click hold (`pending`);
    /// mutates the watch, returns nothing.
    ///
    /// CONTRACT: four sources are watched. Click press (`pick` + the press-answer block below): the
    /// file under the click point is offered, and a click that resolved nothing is held in `pending`
    /// for retry. Keyboard focus: probed every `KEYBOARD_FOCUS_PROBE_MS` while `explorer_foreground`,
    /// offered only when `focus_pick` (key-walk witness + unchanged place) or `click_picked_item`
    /// (held click) says the user put the focus there; a folder/tab/window move lands on an item with
    /// neither witness. Hover: only where `on_hover` asks, via `a_rest_is_a_hover(on_hover, arrived,
    /// probed, settled)` with `settled` = `settled_at.elapsed() >= hover_delay_ms`; a pointer merely
    /// crossing, or parked before the pin went up, is not a hover. Listing selection: only when
    /// `!on_hover`, through `follow_selection` on a click/keyboard/selection-event witness.
    /// UNIT: `hover_delay_ms` ms; `src/shell/explorer_hook/main_loop.rs` passes
    /// `max(hover_delay_ms, settling_delay_ms)`.
    ///
    /// CONTRACT: the first item a watch sees is a baseline rather than a pick; a take-up (`showing`
    /// was `None`) resets to `Self::default()`, a swap (`note_shown`) keeps the listing baselines
    /// (`focused`, `place`, `arrived`, `focused_listing_item`, `press_on_no_item`, selection state,
    /// `walk_at`) and resets the pointer-window readings.
    ///
    /// WHY the hold: the click event ticket (`FocusMoveInput::clicked`) advances once, so a click is
    /// visible on one tick only — the tick on which Explorer's shell may still not answer for the
    /// listing (focus leaving or returning to Explorer). Such a click is held in `pending` and
    /// retried while the hand stays at the point (see the `if !pick` retry block below).
    // Clippy allow: the loop hands self + resolver + the tick inputs (pointer, hover settings,
    // focus-probe clock, focus-move input, foreground, showing); a one-use struct would only
    // mirror the loop.
    #[allow(clippy::too_many_arguments)]
    pub(super) fn follow(
        &mut self,
        resolver: &mut ItemResolver,
        pointer: Option<&PointerTick>,
        on_hover: bool,
        hover_delay_ms: u64,
        last_focus_probe: &mut Instant,
        focus_move: FocusMoveInput,
        explorer_foreground: bool,
        showing: Option<&Path>,
    ) {
        let now = Instant::now();

        // ORDER: `note_focus_move` runs before any early return, so a tick that clears `walk_at`
        // (`moved_otherwise || clicked`) keeps it cleared even when this tick returns (no pin, no
        // pointer, swap) — see `walk_at`.
        self.note_focus_move(focus_move, now);
        let Some(showing) = showing else {
            // No pin up: full reset (`Self::default()`); the next pin re-baselines through
            // `note_shown` from `showing == None` (take-up). A `walk_at` stamped above is wiped too.
            *self = Self::default();
            return;
        };

        if self.showing.as_deref() != Some(showing) {
            // Take-up or swap (`showing` changed — by this watch's own offer or by the preview loop):
            // `note_shown` re-baselines against the new file. WHY no early return: this tick's
            // `focus_move` (click ticket + key walk) was already consumed; returning would drop the
            // click on the file the pin is being swapped to, which arrives on the tick the swap is
            // noticed.
            self.note_shown(showing);
        }

        // ORDER: `note_pin_box` runs before the pointer early-return, so a moved pin drops
        // `pending`/`pointer`/`settled_at`/`probed` even on a tick with no pointer; `pin_moved` feeds
        // `press_is_the_pins_own_gesture` below (see `note_pin_box`).
        let pin_moved = self.note_pin_box(preview_window_rect());

        let Some(&pointer) = pointer else {
            return;
        };

        // UNIT: `threshold` logical px scaled by `dpi / 96` (`KeyboardPointerPause::move_threshold_px(false,
        // dpi)` = `MOUSE_MOVE_PIXELS` 5.0 while the pause is not armed). `pointer == None` (first tick,
        // after a swap, after a pin move) counts as moved and `first`: it sets `settled_at`/`probed`
        // without setting `arrived`.
        let threshold = KeyboardPointerPause::default().move_threshold_px(false, pointer.dpi);
        let first = self.pointer.is_none();
        let moved = match self.pointer {
            Some(last) => {
                (pointer.point.x - last.x).abs() > threshold
                    || (pointer.point.y - last.y).abs() > threshold
            }
            None => true,
        };
        let previous_window = self.window;
        self.window = Some(pointer.window);
        self.pointer = Some(pointer.point);

        if moved {
            if !first {
                self.arrived = true;
            }
            self.settled_at = Some(Instant::now());
            self.probed = false;
        }

        let clicked = focus_move.clicked;

        // Both the current and previous tick's window are classified as menu/flyout chrome only on a
        // press (`window_is_menu_popup_chrome`: shell popups/flyouts + this app's pin/bubble menus):
        // a press on a popup is read either while it is still up (`current_is_chrome`) or on the poll
        // after it closed, when the point reads as the listing it covered (`previous_was_chrome`).
        // Used by `press_is_a_listing` and the `press read` trace; skipped on no-click ticks.
        let (current_is_chrome, previous_was_chrome) = if clicked {
            (
                window_is_menu_popup_chrome(pointer.window),
                previous_window.is_some_and(window_is_menu_popup_chrome),
            )
        } else {
            (false, false)
        };

        // Whether the pointer is on a window of this app's own (`is_our_own_window`: viewer-process
        // windows such as the pin, film host, caption and taskbar stand-in, the bubble/menu slot
        // windows, and the engine page window). `click_is_over_a_listing(over_explorer, over_our_own)`
        // reads a press on such a window standing over a listing as a click on the listing
        // underneath; `press_is_answered` excludes it (`!over_our_own`) so no pin is lowered for it.
        // Computed only on a press or while a click is held (`pending.is_some()`), the only readers.
        let over_our_own = if clicked || self.pending.is_some() {
            is_our_own_window(pointer.window)
        } else {
            false
        };

        // A press on one of the pin's own buttons — the caption's Minimize/Close strip or a sound
        // card's controls (`src/app/seam.rs::pin_button_covers`, published half-open boxes of the
        // standing pin) — is the pin's, not a pick of the file drawn under it: the hook otherwise
        // reads a press on this app's own window as a press on the listing underneath
        // (`press_is_the_pins_chrome`).
        let on_a_pin_button = clicked && pin_button_covers((pointer.point.x, pointer.point.y));
        let on_the_pins_chrome = press_is_the_pins_chrome(clicked, on_a_pin_button);

        // INVARIANT: a press inside the pin's box is the pin's own whatever the hit test names
        // (`press_is_on_the_pin`). A film's host answers `HTTRANSPARENT`, so the window read under the
        // pin's picture is the listing behind it; read as that listing's the press picks no file (a
        // gap between rows) and `pin_press_was_not_a_pick` lowers the pin behind it (see
        // `src/ui/preview_window/pin_lifecycle.rs::lower_pinned_preview`).
        let on_the_pin = press_is_on_the_pin(clicked, pointer.point, self.pin_box);

        // `on_the_pins_menu`: the one-shot menu-press flag (`take_pin_menu_pressed` clears
        // `PIN_MENU_PRESSED`, `src/ui/preview_window/pin_menu.rs::note_pin_menu_pressed`) or a press on
        // the pin menu / bubble window this tick or the previous tick.
        let on_the_pins_menu = press_is_on_the_pins_menu(
            take_pin_menu_pressed(),
            clicked,
            pointer.window,
            previous_window,
        );
        // `the_pins_own_press`: pin-button, inside-pin-box, pin/bubble-menu, or move-tick press
        // (`press_is_the_pins_own_gesture(clicked, pin_moved)`: the pin moved under an unmoved hand,
        // so the point reads whatever the move uncovered). Such a press is the pin's own gesture:
        // excluded from `pick` and the press-answer block below, so a resize, maximize or
        // double-clicked picture cannot lower the pin behind the listing it just moved over.
        let the_pins_own_press = on_the_pins_chrome
            || on_the_pin
            || on_the_pins_menu
            || press_is_the_pins_own_gesture(clicked, pin_moved);

        // A press on the pin's own chrome or menu spends the hand's rest (`probed = true`), so the
        // tick's hover below does not offer the file the panel covered (`a_rest_is_a_hover`):
        // otherwise a menu row's press leaves the hand over a file nobody chose and brings the pin
        // back on it. Covers `press_is_on_the_pins_menu`'s shapes: recorded menu press, panel under
        // the pointer, or panel-was-previous-window on the tick after it closed (the bubble carries
        // its menu in the bubble's own window,
        // `src/shell/explorer_hook/window_state.rs::bubble_window_is_at`). ORDER: before `hovered` is
        // computed below, because the tick that reads the press is the tick that would offer.
        if on_the_pins_chrome || on_the_pins_menu {
            self.probed = true;
        }

        // Clear a held click (`pending = None`) on a pin-button or pin-menu press: a hold from before
        // would otherwise retry after the button's action (e.g. minimize) uncovers the listing, and
        // answer with whatever file the chrome was covering.
        if on_the_pins_chrome || on_the_pins_menu {
            self.pending = None;
        }

        // CONTRACT: every raw `clicked` tick starts with `press_on_no_item = true` (press on toolbar,
        // navigation pane, address/search bar, title bar, empty view, our window or another program).
        // Cleared later only by: a UIA item at the press point (`item_at_point.is_some()`, which also
        // sets `focused_listing_item = true`), the focus probe seeing `focused_in_view &&
        // !focused_listing_item` or a changed focused item, or `!explorer_foreground` (which also
        // clears `focused_listing_item`). Only `listing_item_focused()` reads it (`In-Focus Only`).
        if clicked {
            self.press_on_no_item = true;
        }

        // A hover is due only where `on_hover` (`Update Preview` with `On Hover` on and previews
        // enabled, `src/shell/explorer_hook/main_loop.rs::pin_update_follows_hover`) and
        // `a_rest_is_a_hover(on_hover, arrived, probed, settled)`: the hand has moved (`arrived`),
        // this rest is not spent (`probed`), and `settled_at` is at least `hover_delay_ms` old
        // (`main_loop` passes `max(hover_delay_ms, settling_delay_ms)`). A click is handled by `pick`
        // below whatever `on_hover` says.
        let settled = self
            .settled_at
            .map(|at| at.elapsed() >= Duration::from_millis(hover_delay_ms))
            .unwrap_or(false);
        let hovered = a_rest_is_a_hover(on_hover, self.arrived, self.probed, settled);

        // `over_explorer` = `is_cursor_over_explorer_full(pointer.window)`: the window (or up to 20
        // `GetParent` hops) is a previewable listing (`is_explorer_window`: Explorer frame or owned
        // popup, Common Item Dialog, Everything, Q-Dir, Arke, rustyfiles/GPUI, desktop icon view);
        // this app's own window is tracked as `over_our_own` instead. Computed only on a click, a due
        // hover, or a held click; `over_explorer_known` is `Some` there and reused by
        // `follow_selection`'s closure, which otherwise recomputes it once a witness is due.
        let over_explorer_known = if clicked || hovered || self.pending.is_some() {
            Some(is_cursor_over_explorer_full(pointer.window))
        } else {
            None
        };
        let over_explorer = over_explorer_known.unwrap_or(false);

        // `pick` = this tick's click is a listing pick. `clicked` is `FocusMoveInput::clicked`: on
        // the tick `click_ticket()` advances, `src/shell/explorer_hook/main_loop.rs` sets it to
        // `click_outside_ours()` (`src/app/seam.rs::click_outside_ours`) and swaps the tick's pointer
        // to `PointerTick::of(click_point())`; a click inside this app's own windows is stored as
        // `outside_ours = false` (`src/shell/wheel_input.rs::note_a_press` -> `note_a_click`) and so
        // reads as `clicked = false`. `pinned_mouse_buttons` only drains polled press bits and
        // discards `picked`. The ticket advances once, so a click is visible on one tick only.
        //
        // ORDER: `!on_the_pins_chrome && !on_the_pin` short-circuit before `press_is_a_pick`, so a
        // press on a pin button or inside the pin box books nothing; `press_is_a_pick` runs before
        // `press_is_a_listing`, so a press rejected by the listing gate still books `(point, now)`.
        // `press_is_a_pick` refuses a press at the same spot within `double_click_ms()` when the hand
        // has not moved (> `threshold` px): the second half of a double-click, where the first press
        // opened a folder and the new listing put another row under the parked hand. Without the
        // time window a spot-only rule refused every later click at that pixel while the pin stood
        // there. `pick` gates both the point lookup below and the selection click witness
        // (`follow_selection`'s `clicked`).
        //
        // `press_is_a_listing` = `click_is_over_a_listing(over_explorer, over_our_own)` && the
        // previous window was not destroyed (`window_is_gone(previous_window)`) && neither current
        // nor previous window is menu/flyout chrome (`window_is_menu_popup_chrome`). Both ticks are
        // checked because the press is read while the popup is up (`current_is_chrome`) or on the
        // poll after it closed, when the point reads as the listing it covered
        // (`previous_was_chrome`).
        //
        // `!the_pins_own_press` excludes pin-button, inside-pin-box, pin/bubble-menu and move-tick
        // presses (see above); the press-answer block below has the same gate.
        let pick = clicked
            && !on_the_pins_chrome
            && !on_the_pin
            && self.press_is_a_pick(pointer.point, threshold, now)
            && press_is_a_listing(
                over_explorer,
                over_our_own,
                window_is_gone(previous_window),
                current_is_chrome,
                previous_was_chrome,
            )
            // Move-tick press (same gate as the press-answer block): the pin moved under an unmoved
            // hand, so the point is over whatever the move uncovered; `press_is_a_pick` booked
            // `(point, now)` above, so the second press of the gesture is refused as its other half
            // rather than answered as a pick (`press_is_the_pins_own_gesture`).
            && !the_pins_own_press;

        // WHY: the `press read` trace line runs for every raw `clicked` tick before any gate — the
        // only click trace for a click that reaches none of the arms below (another program, a
        // window that is no listing, a press nothing answers); prints fg, point, window classes,
        // gone, chrome.
        if clicked {
            note_pin_click!(
                "press read  fg {}  at {},{}  win {}  prev win {}  gone {}  chrome {}/{}",
                explorer_foreground as u8,
                pointer.point.x,
                pointer.point.y,
                window_class_of(pointer.window),
                previous_window.map_or_else(|| "none".to_string(), window_class_of),
                window_is_gone(previous_window) as u8,
                current_is_chrome as u8,
                previous_was_chrome as u8,
            );
        }

        // Drop item + view caches (`forget_item`, `forget_window_views`) on every raw `clicked` tick,
        // before every press shape below: the loop's drop on `front.changed` fires only on a
        // foreground flip (`src/shell/explorer_hook/pin_front.rs::PinFront`), and a press inside the
        // already-active Explorer frame moves no foreground; a stale view set would answer the click
        // with the file the pin already shows (`answer_click` would then hold the shown file instead
        // of resolving the new one). The retry drops both again before its fresh lookup.
        if clicked {
            resolver.forget_item();
            resolver.forget_window_views();
        }

        // Press-answer block: runs for a raw `clicked` tick whose window is a listing
        // (`press_is_answered`: `over_explorer && !over_our_own && !window_is_gone(previous_window)`)
        // and not `the_pins_own_press`. Every such press is answered whatever it named: a previewable
        // media file raises the pin (`press_pinned_preview`), while a folder, a non-media file, or no
        // row at all puts it behind (`pin_press_was_not_a_pick` -> `PreviewMessage::PinNoPick`, which
        // lowers behind the press frame and ends the press's front debt). Not limited to `pick`: a
        // press on the path bar/toolbar picks no file yet still owes the listing its lower, and
        // leaving the pin in front of the listing was the fault.
        //
        // The raise is gated on `pick`: a non-picked press (double-click's second half) that names a
        // media file neither raises nor lowers (`picked = pick` is false and the media arm returns
        // without lowering); a press on a shell menu over the rows is still `over_explorer` via its
        // owner chain and is answered behind when the row lookup names no file.
        //
        // A UIA row whose file the shell has not named yet (`Some(None)`) is left for the retry below
        // rather than guessed either way: it is lowered only when the Everything pre-raise was made.
        // A press the pin itself answers (`the_pins_own_press`) is excluded: the pin is being used
        // and what it stands over does not change.
        //
        // Cache this tick's press-answer lookup (`Some(under_the_point)`, set only inside the block
        // below) so the pick arm reuses it instead of re-querying COM/UIA.
        let mut click_resolved: Option<Option<PathBuf>> = None;
        if !the_pins_own_press
            && press_is_answered(
                clicked,
                over_explorer,
                over_our_own,
                window_is_gone(previous_window),
            )
        {
            // WHY raise before the row read on an Everything pick: Everything's rows are read out of
            // its own process via synchronous `LVM_*` (`SendMessageTimeoutW`,
            // `src/shell/explorer_hook/list_view.rs`), so the read waits on the thread handling this
            // click and the click's activation would put the Everything window over the pin for the
            // whole wait. `raised_on_the_press` belongs to the press, not the file: a press that
            // named no file is answered behind below in this same pass (`Some(None)` gives the raise
            // back); every other listing answers in-process and is raised where its file is.
            let raised_on_the_press = pick
                && item_window_of(pointer.window)
                    .is_some_and(|window| window.is(Listing::Everything));
            if raised_on_the_press {
                press_pinned_preview(press_frame(&pointer));
            }

            // Read the row (`under_the_point` + UIA `item_at_point`) for every press, not only the
            // ones the shell's row answered: the shell's row can lag the click a tick or more, and a
            // click it has not named yet is still the file the press picked — answering "no pick"
            // lowered the pin behind the listing it picked in and ended the press's front debt
            // (`pin_press_was_not_a_pick` -> `PreviewMessage::PinNoPick`, `PinFrontOwed`). A row gap
            // and a folder still read as no file either way (`None` / `Some(Some(dir))`).
            let under_the_point = get_file_under_cursor(resolver, &pointer);
            let item_at_point = uia_item_from_point(resolver, pointer.point, false);
            if item_at_point.is_some() {
                // UIA names an item at the point: the user is selecting it, so `In-Focus Only`
                // counts the listing as in focus at once instead of waiting out the next focus-probe
                // tick (`press_on_no_item = false; focused_listing_item = true`).
                self.press_on_no_item = false;
                self.focused_listing_item = true;
            }
            let row = match item_at_point {
                Some(_) => Some(under_the_point.as_deref()),
                None => under_the_point.as_deref().map(Some),
            };
            let picked = match &row {
                Some(Some(path)) if !path.is_dir() && is_media_file(path) => {
                    if pick && !raised_on_the_press {
                        press_pinned_preview(press_frame(&pointer));
                    }
                    pick
                }
                Some(Some(_)) | None => {
                    pin_press_was_not_a_pick(press_frame(&pointer));
                    false
                }
                // UIA item with no file path: picked nothing; only an Everything pre-raise is given
                // back here (`pin_press_was_not_a_pick` -> `PinNoPick`, which ends `PinFrontOwed`),
                // never lowering a pin the press did not raise.
                Some(None) => {
                    if raised_on_the_press {
                        pin_press_was_not_a_pick(press_frame(&pointer));
                    }
                    false
                }
            };
            note_pin_click!(
                "press answer  pick {}  row {}  at {},{}",
                picked as u8,
                row.is_some() as u8,
                pointer.point.x,
                pointer.point.y,
            );
            click_resolved = Some(under_the_point);
        }

        // `pick` already passed `press_is_a_listing` (listing under the pointer, window alive, not
        // chrome), so neither source below re-asks whether a listing is there. A hover is not a pick
        // and is read only over a listing (`over_explorer`), not over this app's own window
        // (`over_our_own`).
        if pick || (hovered && over_explorer) {
            self.probed = true;

            let resolved_path = match click_resolved {
                Some(cached) => cached,
                None => get_file_under_cursor(resolver, &pointer),
            };
            if let Some(path) = resolved_path {
                // A resolved path is answered however it turns out: `offer` skips the shown and
                // non-previewable files (and an in-flight one); `answer_click` clears `pending` for
                // any path != showing, or re-arms/keeps the hold on the shown file — nothing retried.
                let offered = self.offer(&path, showing);
                self.answer_click(&path, showing, pick, now, pointer.point);
                trace_click(
                    &pointer,
                    showing,
                    over_explorer,
                    pick,
                    Some(&path),
                    offered,
                    self.pending.as_ref().map(|held| now - held.at),
                );
            } else if pick {
                // Pick resolved nothing: the click ticket is spent (one tick only) and no later tick
                // sees it, while Explorer's shell commonly lags the click — focus leaving the pinned
                // window and returning to Explorer are both read before UIA has caught up. Hold it
                // in `pending` (`at = now`, click point, `click_place`) and retry on later `!pick`
                // ticks below rather than drop it.
                self.pending = Some(PendingClick {
                    at: now,
                    point: pointer.point,
                    place: click_place(resolver, &pointer),
                });
                trace_click(
                    &pointer,
                    showing,
                    over_explorer,
                    true,
                    None,
                    false,
                    Some(Duration::ZERO),
                );
            }
        }

        // Retry the held click once the shell may have caught up: runs only on a `!pick` tick and
        // only while `pending` is `Some`; `pending` is set only by a click (`follow` /
        // `answer_click`), never by a hover, so a tick that never saw a click offers nothing here.
        if !pick {
            // Copy the hold's own facts out before any release/`answer_click` below can mutate `pending`.
            let held = self.pending.as_ref().map(|held| (held.at, held.point));

            if let Some((at, point)) = held {
                // Release conditions (any one -> `pending = None` + trace): `expired` (`now - at >
                // PIN_CLICK_RETRY_MS`, strict, 500 ms), `moved` (current pointer vs `pending.point`
                // > `threshold` px), `relisted` (`!expired && !moved && click_place_changed`). The
                // place is not asked when the other two already answered because `click_place`
                // queries the view (COM/UIA; URL + view handle, no folder walk).
                let expired = now - at > Duration::from_millis(PIN_CLICK_RETRY_MS);
                // Hand left the click point beyond `threshold` px: release rather than resolve the
                // file now under it (not the file clicked).
                let moved = (pointer.point.x - point.x).abs() > threshold
                    || (pointer.point.y - point.y).abs() > threshold;
                // `click_place_changed` saw the listing under the pointer differ from
                // `pending.place` (folder/tab/window move): what the point holds landed under an
                // unmoved hand, so release rather than answer it.
                let relisted = !expired && !moved && self.click_place_changed(resolver, &pointer);

                if expired || moved || relisted {
                    // Expired/moved/relisted: release and trace; a click held past
                    // `PIN_CLICK_RETRY_MS` (500 ms) is not worth showing a stale file beside it.
                    self.pending = None;
                    trace_click(
                        &pointer,
                        showing,
                        over_explorer,
                        false,
                        None,
                        false,
                        Some(now - at),
                    );
                } else if click_is_over_a_listing(over_explorer, over_our_own) {
                    // Hand at the click point, hold live, and `click_is_over_a_listing(over_explorer,
                    // over_our_own)` (Explorer or one of our windows): the shell is asked what file is
                    // at the point. Accepts `over_our_own` because the shell answers the file at the
                    // point while a pin window stands over the listing as readily as over Explorer's;
                    // gating on Explorer's own window made a click on a pinned window unanswerable
                    // for the whole hold.
                    //
                    // ORDER: drop both caches (`forget_item`, `forget_window_views`) before the
                    // lookup, not just the item memo: a retry asks about a listing that has since
                    // caught up. The item memo stores a no-file answer and a folder answer the same
                    // way as a hit (`Option<PathBuf>`, `ItemResolver::remember_item`), and the view
                    // set would re-run the stale walk. One walk per tick, only while held.
                    //
                    // CONTRACT: a resolved path is answered by `offer` + `answer_click` — path !=
                    // showing clears `pending`; path == showing keeps the hold (retry leaves `at`,
                    // raw `clicked` re-arms `at = now`) and `offer` declines it.
                    resolver.forget_item();
                    resolver.forget_window_views();

                    match get_file_under_cursor(resolver, &pointer) {
                        Some(path) => {
                            // Resolved a folder: the click picked nothing the pin can show, so
                            // `pin_press_was_not_a_pick` gives back the raise the press made;
                            // `answer_click` then clears `pending` (folder != showing).
                            if path.is_dir() {
                                pin_press_was_not_a_pick(press_frame(&pointer));
                            }
                            let offered = self.offer(&path, showing);
                            self.answer_click(&path, showing, clicked, now, pointer.point);
                            trace_click(
                                &pointer,
                                showing,
                                over_explorer,
                                false,
                                Some(&path),
                                offered,
                                self.pending.as_ref().map(|held| now - held.at),
                            );
                        }
                        None => trace_click(
                            &pointer,
                            showing,
                            over_explorer,
                            false,
                            None,
                            false,
                            Some(now - at),
                        ),
                    }
                }
            }
        }

        // Keyboard-focus pick: probe the foreground listing's focused item every
        // `KEYBOARD_FOCUS_PROBE_MS` while Explorer is foreground (shared
        // `last_keyboard_focus_probe` throttle clock with the hover path). Unlike the hover path
        // (`src/shell/explorer_hook/main_loop.rs`), this does not gate on
        // `should_probe_keyboard_focus`'s recent-navigation window, so it also catches a focus
        // change with no key input seen recently.
        // A changed item is offered only when `focus_pick` (key walk in the same place) or
        // `click_picked_item` (the held click) says the user put it there; a folder, tab or
        // window move lands on an item without either witness. `focused_listing_item` here is
        // the `In-Focus Only` probe result (`PinUpdateWatch::listing_item_focused`), cleared
        // whenever Explorer is not foreground.
        if !explorer_foreground {
            self.focused_listing_item = false;
            self.press_on_no_item = false;
        } else if last_focus_probe.elapsed() >= Duration::from_millis(KEYBOARD_FOCUS_PROBE_MS) {
            *last_focus_probe = Instant::now();

            let focused_item = get_focused_explorer_item(resolver);
            let focused_in_view = focused_item.is_some() && the_file_view_holds_the_keyboard();
            if focused_in_view && !self.focused_listing_item {
                self.press_on_no_item = false;
            }
            self.focused_listing_item = focused_in_view;

            if let Some(focused) = focused_item {
                let key = FocusedItemKey::new(focused.item.name.clone(), &focused.item.bounds);
                let changed = self.focused.as_ref() != Some(&key);
                let known = self.focused.is_some();
                self.focused = Some(key);

                if changed {
                    self.press_on_no_item = false;
                    // The place the focus landed in (`focused_item_location`): tells a key walk
                    // from a folder/tab/window move (`focus_pick`). Read for the first item too —
                    // a baseline is taken in a place.
                    let place = focused_item_location(resolver, &focused);

                    // A place alone cannot decide: an item provider often reports no `drawn_in`
                    // window, so `focused_item_location` -> `anchored_view_context` falls back to
                    // the frame's remembered view (the pointer's last tab) — a tab switch or an
                    // Enter-opened folder can read as the watched place. Hence the key-walk
                    // witness: `focus_pick` = prior item known && `note_place` reported no change
                    // && walk live (`focus_moved_by_key`).
                    //
                    // A click moves focus too and is read here because the view reports it as the
                    // focus move, from its own side (where the point hit test answers for whatever
                    // is on top): `click_picked_item` matches the held click's point/box/place;
                    // any other click is not this pick.
                    let by_key = self.focus_pick(place.clone(), known, now);
                    let bounds = focused.item.bounds;
                    let by_click = self.click_picked_item(
                        (bounds.left, bounds.top, bounds.right, bounds.bottom),
                        place.as_ref(),
                        now,
                    );

                    if by_key || by_click {
                        if let Some(path) = resolve_focused_item_to_path(resolver, &focused) {
                            let offered = self.offer(&path, showing);

                            // Trace `click` vs `key`: probe counters cannot tell a click that
                            // was lost to the wrong reading.
                            note_pin_click!(
                                "focus pick  by {}  at {},{}  file {}  offered {}",
                                if by_click { "click" } else { "key" },
                                pointer.point.x,
                                pointer.point.y,
                                trace_name(&path),
                                offered as u8,
                            );
                        }
                    }
                }
            }
        }

        // Selection pick: runs when `!on_hover` (`On Hover` off, or previews disabled — see
        // `src/shell/explorer_hook/main_loop.rs::pin_update_follows_hover`); a pick only needs the
        // listing's selection to change, so it runs every tick rather than only where the
        // press/focus arms above answered (`PinUpdateWatch::follow_selection`).
        if !on_hover {
            // `over_explorer_known` is `Some` only on a click/held-click tick; otherwise the
            // closure calls `is_cursor_over_explorer_full`, which `follow_selection` only invokes
            // once a witness is due.
            self.follow_selection(resolver, &pointer, showing, pick, || {
                over_explorer_known.unwrap_or_else(|| is_cursor_over_explorer_full(pointer.window))
            });
        }
    }

    /// Whether the press just read is a pick of its own, or the later press of one gesture.
    ///
    /// CONTRACT: a press is a pick iff no press was booked yet, or it is past the gesture
    /// (`now - at > double_click_ms()`, the system double-click interval) or moved (`|dx|` or
    /// `|dy|` > `threshold` px). Every press books `(point, now)` on the way out, so a
    /// triple-click's third press is refused as well. The result gates both doors: the point
    /// lookup (`pick` in `follow`) and the listing's selection witness (`pick` passed as
    /// `clicked` to `follow_selection`).
    ///
    /// WHY the time window: a double-click that opens a folder leaves the new listing drawn under
    /// a hand that did not move; a spot-only rule refused every later click at that pixel (the
    /// pin stands there and stops following), and the place cannot separate the two (both read the
    /// new folder). With time, only the gesture's second press is refused and a click past the
    /// window is a pick however still the hand was. No cost: a different row is crossed by hand; a
    /// click on the shown file is declined by `offer`; a slow double-click on one file has nothing
    /// new to ask for.
    /// UNIT: `threshold` px (DPI-scaled via `KeyboardPointerPause::move_threshold_px`);
    /// `now`/`at` `Instant`.
    pub(super) fn press_is_a_pick(&mut self, point: POINT, threshold: i32, now: Instant) -> bool {
        let pick = self.press_point.is_none_or(|(last, at)| {
            let past_the_gesture =
                now.saturating_duration_since(at) > Duration::from_millis(double_click_ms());
            let moved =
                (point.x - last.x).abs() > threshold || (point.y - last.y).abs() > threshold;

            past_the_gesture || moved
        });
        self.press_point = Some((point, now));
        pick
    }

    /// Re-baseline the watch on the file the pin shows now (`showing`).
    ///
    /// CONTRACT: previous `showing == None` (a pin taken up) starts from `Self::default()` —
    /// keyboard item, place, `arrived`, selection state and `walk_at` all clear. A swap (previous
    /// `showing` was `Some`) keeps the listing/hand state — `focused`, `place`, `arrived`,
    /// `focused_listing_item`, `press_on_no_item`, `sel_place`, `sel_selected`, the three
    /// `sel_*_ticket` fields, `sel_needs_rebaseline`, `walk_at` — and resets only the
    /// pointer-window readings (`pointer`, `window`, `pin_box`, `settled_at`, `probed`,
    /// `pending`, `press_point`).
    ///
    /// WHY: the kept state belongs to the listing, not the pin; forgetting it made the first
    /// selection after a swap read as a baseline instead of a pick. The pointer-window readings
    /// are reset because a swap can move the window and a parked pointer is not a hover. A
    /// take-up is a new watch: what the keyboard is on when a pin comes up is a baseline, not a
    /// choice.
    pub(super) fn note_shown(&mut self, showing: &Path) {
        let mut next = Self {
            showing: Some(showing.to_path_buf()),
            ..Self::default()
        };

        if self.showing.is_some() {
            next.focused = self.focused.clone();
            next.place = self.place.clone();
            next.arrived = self.arrived;
            next.focused_listing_item = self.focused_listing_item;
            next.press_on_no_item = self.press_on_no_item;
            // Selection state belongs to the listing like the keyboard item: a swap is a new file
            // in the same listing, so the next change is still a pick
            // (`PinUpdateWatch::follow_selection`).
            next.sel_place = self.sel_place.clone();
            next.sel_selected = self.sel_selected.clone();
            next.sel_keyboard_ticket = self.sel_keyboard_ticket;
            next.sel_event_ticket = self.sel_event_ticket;
            next.sel_wheel_ticket = self.sel_wheel_ticket;
            next.sel_needs_rebaseline = self.sel_needs_rebaseline;
            // The key-walk witness belongs to the listing too: dropping it on a swap lost the
            // focus pick of a held key on the tick the pin was shown another file.
            next.walk_at = self.walk_at;
        }

        *self = next;
    }

    /// Record one tick's focus-move witness (`FocusMoveInput`): `walked_by_key` stamps
    /// `walk_at = now`; `moved_otherwise || clicked` then clears it.
    ///
    /// ORDER: the clear runs after the stamp, so a chord (walked key plus modifier, e.g.
    /// `Ctrl+PageDown`) reads as a command, not a walk. A tick with neither flag leaves `walk_at`
    /// alone; the `KEYBOARD_FOCUS_INPUT_GRACE_MS` window expires it.
    pub(super) fn note_focus_move(&mut self, input: FocusMoveInput, now: Instant) {
        if input.walked_by_key {
            self.walk_at = Some(now);
        }

        if input.moved_otherwise || input.clicked {
            // After the stamp: a chord (e.g. Ctrl+PageDown) is a command, not a walk.
            self.walk_at = None;
        }
    }

    /// Record the pin window's box and report whether it moved since the previous tick:
    /// `known && the_pin_window_moved(old, new)`. The first reading is a baseline, not a move.
    ///
    /// CONTRACT: on a move clears `pending`, `pointer`, `settled_at` and `probed` (readings
    /// taken against the old box) and keeps `arrived`, `press_point` and all listing baselines;
    /// `pin_box` always takes the new value.
    /// WHY not `note_shown`: a swap also forgets `press_point`, but the move a double-click
    /// makes is asked for by that gesture's press — the booked press is what refuses the
    /// gesture's next press as its other half (`press_is_a_pick`).
    pub(super) fn note_pin_box(&mut self, pin_box: Option<(i32, i32, i32, i32)>) -> bool {
        let known = self.pin_box.is_some();
        let moved = known && the_pin_window_moved(self.pin_box, pin_box);
        self.pin_box = pin_box;

        if moved {
            // A held click was made against a window that is not there now; what the hand is over
            // is whatever the move uncovered.
            self.pending = None;
            self.pointer = None;
            self.settled_at = None;
            self.probed = false;
        }

        moved
    }

    /// Whether a focus that moved onto another item is a keyboard pick: a prior focused item
    /// existed (`known`), `note_place` reported no changed place, and the key-walk witness is
    /// live (`focus_moved_by_key`).
    ///
    /// WHY `note_place` drops the baseline on `None`: the shell cannot describe a view while it
    /// navigates, so the landing on a new folder's first item has no place; keeping the old place
    /// made the user's next key press read as another folder change and swallowed one pick per
    /// folder change. With no place in hand the next read establishes a baseline; a move the
    /// keyboard did not make is refused by `focus_moved_by_key` either way.
    pub(super) fn focus_pick(
        &mut self,
        place: Option<HoverLocation>,
        known: bool,
        now: Instant,
    ) -> bool {
        let landed = self.note_place(place);

        known && !landed && self.focus_moved_by_key(now)
    }

    /// Whether a key walk is the live witness for a focus move: `walk_at` is within
    /// `KEYBOARD_FOCUS_INPUT_GRACE_MS` of `now` (`recent_elapsed_within`, inclusive).
    ///
    /// WHY paired with the place: a focused item often reports no `drawn_in` window, so
    /// `focused_item_location` falls back to the frame's remembered (pointer) view; a tab switch,
    /// Enter-opened folder or window move can read as the watched place.
    pub(super) fn focus_moved_by_key(&self, now: Instant) -> bool {
        recent_elapsed_within(
            self.walk_at.map(|at| now.saturating_duration_since(at)),
            KEYBOARD_FOCUS_INPUT_GRACE_MS,
        )
    }

    /// Whether the held click (`pending`) is what moved the focus onto the item at `bounds`: hold
    /// not expired (`now - pending.at <= PIN_CLICK_RETRY_MS`), click point inside `bounds`
    /// (`point_in_box`, exclusive right/bottom), and both the click's `place` and `place`
    /// answered and unchanged (`hover_location_changed`).
    ///
    /// WHY read the focus: Explorer gives the clicked item keyboard focus, and the view reports
    /// it from its own side, where the hit test answers for whatever window is on top. The
    /// click's own `place` names the listing clicked — the watch's `place` is the keyboard's last
    /// read.
    pub(super) fn click_picked_item(
        &self,
        bounds: (i32, i32, i32, i32),
        place: Option<&HoverLocation>,
        now: Instant,
    ) -> bool {
        let Some(pending) = &self.pending else {
            return false;
        };

        if now.saturating_duration_since(pending.at) > Duration::from_millis(PIN_CLICK_RETRY_MS) {
            return false;
        }

        if !point_in_box(pending.point, bounds) {
            return false;
        }

        let (Some(clicked_in), Some(here)) = (pending.place.as_ref(), place) else {
            return false;
        };

        !hover_location_changed(clicked_in, here)
    }

    /// Whether the listing the held click was made in is no longer the one under the pointer:
    /// compares `pending.place` with a fresh `click_place` via `hover_location_changed`.
    ///
    /// CONTRACT: false when the click recorded no `place` or `click_place` answers `None` (a
    /// shell that described nothing is not a moved listing); the click is then left to its own
    /// point lookup. WHY: a retry must not answer about the point out of a listing that replaced
    /// the clicked one.
    fn click_place_changed(&self, resolver: &mut ItemResolver, pointer: &PointerTick) -> bool {
        let Some(clicked_in) = self.pending.as_ref().and_then(|held| held.place.as_ref()) else {
            return false;
        };

        click_place(resolver, pointer).is_some_and(|here| hover_location_changed(clicked_in, &here))
    }

    /// Record the place the keyboard-focused item was read in; true when the watch's `place` was
    /// known and changed (`take_place`) — another folder, another tab, another window.
    ///
    /// CONTRACT: `None` clears `self.place` and returns false; first `Some` baselines and returns
    /// false; a changed `Some` returns true (a landing/baseline, not a pick).
    /// WHY clear on `None`: the item moved and the only place in hand is the one it moved out of,
    /// and a view mid-navigation cannot be described — keeping the old place made the next key
    /// press read as that folder change rather than as a pick (see `focus_pick`).
    pub(super) fn note_place(&mut self, place: Option<HoverLocation>) -> bool {
        let Some(place) = place else {
            self.place = None;
            return false;
        };

        take_place(&mut self.place, place)
    }

    /// Update the click hold from the file resolved for it: the file the pin already shows
    /// (`same_path`) with a click in hand (`clicked || pending.is_some()`) keeps/re-arms the hold;
    /// any other resolved file clears `pending`.
    ///
    /// CONTRACT: a fresh click (`clicked`) re-arms `pending` with `at = now`, the new `point`,
    /// and the previous `pending.place` carried forward (never re-read). A retry (not clicked)
    /// with a held click on the shown file leaves `at` untouched. A hover (not clicked, no
    /// pending) on the shown file arms nothing.
    ///
    /// WHY: `offer` declines the shown file silently; treating that as `resolved` lost the first
    /// click after a pin was focused every time. Hold until a non-shown file is named or
    /// `PIN_CLICK_RETRY_MS` expires. WHY the clock never moves on a retry: re-arming would slide
    /// the window on every tick and hold a spent click as long as the hand stayed still.
    pub(super) fn answer_click(
        &mut self,
        path: &Path,
        showing: &Path,
        clicked: bool,
        now: Instant,
        point: POINT,
    ) {
        if same_path(path, showing) && (clicked || self.pending.is_some()) {
            if clicked {
                // Carry the previous `place` forward, never re-read: the press bit is already
                // spent by this tick, and the view now answers for the retry — a fresh read would
                // compare the retry against the listing the click produced and never release it.
                let place = self.pending.take().and_then(|held| held.place);
                self.pending = Some(PendingClick {
                    at: now,
                    point,
                    place,
                });
            }

            return;
        }

        self.pending = None;
    }

    /// Offer `path` to the pin: the only place the watch asks for a preview swap.
    ///
    /// CONTRACT: false (no offer) when the pin window moved since the tick's box
    /// (`the_pin_window_moved` vs `src/app/seam.rs::preview_window_rect`) or
    /// `same_path(path, showing)`; true without calling
    /// `src/ui/preview_window/requests.rs::update_pinned_preview` when the file is in flight
    /// (`crate::app::seam::pin_is_on_its_way_to`) or not previewable (`is_media_file`). The bool
    /// feeds only the trace `offered` field; `answer_click` decides the hold independently.
    ///
    /// WHY no swap for a non-previewable file: Explorer selects files no kind claims, and a blank
    /// or self-hovered pin is worse than staying put. WHY in-flight returns true: the press named
    /// a file the pin is already going to, and the preview loop drops it anyway
    /// (`src/ui/preview_window/requests.rs::show_pinned_file`,
    /// `src/app/seam.rs::PIN_FILE_IN_FLIGHT`); this branch avoids the send and traces
    /// `PICK dropped`.
    fn offer(&self, path: &Path, showing: &Path) -> bool {
        // Re-check the box at offer time: the lookup walks the shell and the pin can move while
        // it does (the double-click restore is the case); what the move uncovered is a file the
        // hand never clicked (`note_pin_box`).
        if the_pin_window_moved(self.pin_box, preview_window_rect()) {
            return false;
        }

        if same_path(path, showing) {
            return false;
        }

        // Already in flight: the pin's own path is the old showing until the new file is
        // installed, so a press on the incoming file would otherwise read as a new pick. See
        // `src/ui/preview_window/pin_install.rs::note_the_pin_file_in_flight` and
        // `crate::app::seam::pin_is_on_its_way_to`; `show_pinned_file` drops the same fact.
        if crate::app::seam::pin_is_on_its_way_to(path) {
            note_pin_click!("PICK dropped: already in flight");
            return true;
        }

        if !is_media_file(path) {
            return true;
        }

        update_pinned_preview(path);
        true
    }

    /// Follow the listing's own selection for one tick: offer the file the view under the pointer
    /// holds selected when it changed in the watched listing.
    ///
    /// Runs when `Update Preview` is on and `!on_hover` (`On Hover` off, or previews disabled —
    /// `src/shell/explorer_hook/main_loop.rs::pin_update_follows_hover`). It catches the first
    /// click after the pin takes the focus, which the press (spent before the shell catches up)
    /// and the focus read (only while Explorer is foreground) both miss.
    ///
    /// INVARIANT: selection is read only on a witness, never on a clock — the tick's `pick` (a
    /// click that passed the pick rule, passed as `clicked`), a keyboard walk ticket
    /// (`src/app/seam.rs::last_keyboard_action`), or a listing selection/focus event
    /// (`src/shell/explorer_hook/selection_events.rs::listing_selection_changed`,
    /// `src/app/seam.rs::selection_event_ticket`). A wheel notch is not a witness: an advance
    /// only updates `sel_wheel_ticket` and, with no other witness due, sets `sel_needs_rebaseline`.
    /// No witness due => no read, no offer; not over Explorer => no read (`over_explorer`), since
    /// a listing the hand is not in holds no pick.
    ///
    /// CONTRACT: a due keyboard/selection-event witness is not spent until `selection_witness`
    /// runs after the `over_explorer()` and `click_place` gates, so a gated tick leaves it due;
    /// the no-witness branch calls `selection_witness` early only to advance tickets/wheel
    /// baseline. `Click` is this tick's flag, not a stored ticket.
    fn follow_selection(
        &mut self,
        resolver: &mut ItemResolver,
        pointer: &PointerTick,
        showing: &Path,
        clicked: bool,
        over_explorer: impl FnOnce() -> bool,
    ) {
        let keyboard_ticket = crate::app::seam::last_keyboard_action();
        let selection_event_ticket = crate::app::seam::selection_event_ticket();
        let wheel_ticket = crate::app::seam::wheel_ticks_seen();

        // No witness due: read nothing; `selection_witness` still advances tickets and the wheel
        // baseline (a wheel advance sets `sel_needs_rebaseline`).
        if self
            .selection_witness_due(clicked, keyboard_ticket, selection_event_ticket)
            .is_none()
        {
            let _ = self.selection_witness(
                clicked,
                keyboard_ticket,
                selection_event_ticket,
                wheel_ticket,
            );
            return;
        }
        if !over_explorer() {
            return;
        }

        // Place under the pointer (`src/shell/explorer_hook/locations.rs::click_place`): cheap
        // look, no folder walk — `place_of_window` -> `anchored_view_context(..., false)` reads
        // the view's URL + view handle (a folder view's URL names the folder; a search URL
        // carries its query). `None` (no listing, or no answered fact) returns before the read
        // and leaves the selection baseline untouched.
        let Some(place) = click_place(resolver, pointer) else {
            return;
        };
        let Some(witness) = self.selection_witness(
            clicked,
            keyboard_ticket,
            selection_event_ticket,
            wheel_ticket,
        ) else {
            return;
        };
        let selected = selected_file_in_view(resolver, pointer);

        let clicked = witness == SelectionWitness::Click;
        if let Some(path) = self.note_selection(place, selected, clicked) {
            // A folder is not a previewable file. Demote the pin only for a held click
            // (`pending.is_some()`): a press already answered at the point (file or folder via
            // `is_dir` there) cleared `pending`, and a stale folder selection must not undo that
            // pick (`answer_click`).
            if path.is_dir() && self.pending.is_some() {
                pin_press_was_not_a_pick(press_frame(pointer));
            }
            self.offer(&path, showing);
        }
    }

    /// Which selection witness this tick is owed, without spending any ticket: `Click` when
    /// `clicked` (the tick's `pick`, a click that passed the pick rule); else `Keyboard` when
    /// `sel_keyboard_ticket` is `Some(seen)` and `src/app/seam.rs::last_keyboard_action`
    /// advanced; else `SelectionEvent` when `sel_event_ticket` advanced against
    /// `src/app/seam.rs::selection_event_ticket` (`src/shell/explorer_hook/selection_events.rs`);
    /// else `None`.
    ///
    /// ORDER: click > keyboard > selection event.
    /// CONTRACT: tickets are `None` on the first tick of a watch, so nothing that happened before
    /// the pin went up is a pick; spending happens only in `selection_witness`, after
    /// `follow_selection`'s gates for a due keyboard/selection-event witness, so that witness
    /// stays due on the next tick. `Click` is this tick's flag, not a stored ticket.
    pub(super) fn selection_witness_due(
        &self,
        clicked: bool,
        keyboard_ticket: u64,
        selection_event_ticket: u64,
    ) -> Option<SelectionWitness> {
        if clicked {
            return Some(SelectionWitness::Click);
        }

        let keyboard_advanced = self
            .sel_keyboard_ticket
            .is_some_and(|seen| keyboard_ticket != seen);
        if keyboard_advanced {
            return Some(SelectionWitness::Keyboard);
        }

        let selection_event_advanced = self
            .sel_event_ticket
            .is_some_and(|seen| selection_event_ticket != seen);
        if selection_event_advanced {
            return Some(SelectionWitness::SelectionEvent);
        }

        None
    }

    /// Resolve this tick's witness and advance all three stored tickets (`sel_keyboard_ticket`,
    /// `sel_event_ticket`, `sel_wheel_ticket`) to the current values.
    ///
    /// CONTRACT: with no due witness, a wheel advance sets `sel_needs_rebaseline` and returns
    /// `None`; a due witness is returned after clearing `sel_place`/`sel_selected` and the flag
    /// if `sel_needs_rebaseline` was set (a scroll-only tick re-baselines instead of offering a
    /// stale selection). On the first tick the ticket fields are `None`, so no ticket witness can
    /// fire (a click still can).
    ///
    /// WHY a wheel is no witness: it scrolls the list under a parked hand without picking
    /// anything (`src/shell/explorer_hook/selection_events.rs::is_a_listing_selection_event`
    /// excludes `EVENT_OBJECT_SELECTIONWITHIN`).
    pub(super) fn selection_witness(
        &mut self,
        clicked: bool,
        keyboard_ticket: u64,
        selection_event_ticket: u64,
        wheel_ticket: u64,
    ) -> Option<SelectionWitness> {
        let wheel_advanced = self
            .sel_wheel_ticket
            .is_some_and(|seen| wheel_ticket != seen);
        let due = self.selection_witness_due(clicked, keyboard_ticket, selection_event_ticket);

        self.sel_keyboard_ticket = Some(keyboard_ticket);
        self.sel_event_ticket = Some(selection_event_ticket);
        self.sel_wheel_ticket = Some(wheel_ticket);

        let Some(witness) = due else {
            if wheel_advanced {
                self.sel_needs_rebaseline = true;
            }
            return None;
        };

        if self.sel_needs_rebaseline {
            self.sel_place = None;
            self.sel_selected = None;
            self.sel_needs_rebaseline = false;
        }

        Some(witness)
    }

    /// Record the listing's selected file and return the path the pin is owed, if any.
    ///
    /// CONTRACT: with `clicked`, `Some(path)` is offered whenever the shell names a selection —
    /// even in a new listing (`take_place` still updates `sel_place`; it is that click's pick) —
    /// and sets `sel_selected`; `None` returns `None` and keeps the old `sel_selected` standing
    /// for the change read later. Without `clicked`: a first sighting (`!known`), a changed place,
    /// or a first non-`None` selection after a miss re-baselines `sel_selected` and returns
    /// `None`; a `None` selection is a miss and keeps the baseline; a different `Some(path)` is
    /// the pick (`sel_selected` updated, path returned); the same file returns `None`.
    ///
    /// WHY misses keep the baseline: a pointer over a gap, a UIA element naming no item or a
    /// transient shell failure would else make the same file's return look like a pick.
    pub(super) fn note_selection(
        &mut self,
        place: HoverLocation,
        selected: Option<PathBuf>,
        clicked: bool,
    ) -> Option<PathBuf> {
        let known = self.sel_place.is_some();
        let changed = take_place(&mut self.sel_place, place);

        if clicked {
            // Click: the shell's selection is the pick once caught up; when `selected` is `None`
            // the old `sel_selected` stays standing for the change read later.
            if let Some(path) = selected {
                self.sel_selected = Some(path.clone());
                return Some(path);
            }
            return None;
        }

        if !known || changed {
            self.sel_selected = selected;
            return None;
        }

        let Some(path) = selected else {
            // `None` in the watched listing is a miss, not a deselection: keep the baseline so
            // the same file's return is not read as a pick (gap under pointer, UIA miss,
            // transient shell failure).
            return None;
        };

        if self.sel_selected.is_none() {
            // Baseline was a miss: the first file actually seen is the baseline, not a pick.
            self.sel_selected = Some(path);
            return None;
        }

        if Some(&path) != self.sel_selected.as_ref() {
            self.sel_selected = Some(path.clone());
            return Some(path);
        }

        None
    }
}

/// Whether the pin window's box changed between two readings (`before != now`); the move rule
/// behind `PinUpdateWatch::note_pin_box` (retry hold, settle, probe, press gesture) and the
/// offer-time re-check in `PinUpdateWatch::offer`.
///
/// CONTRACT: `Option` comparison; `None -> Some` and `Some -> None` both count as moved (a box
/// that could not be read is a reading, not an absence — while a pin is up the window is expected
/// to stand), and `None -> None` is not moved. `note_pin_box` guards its first reading (`known`),
/// so its `None -> Some` is a baseline rather than a move.
///
/// WHY the box is a parameter: the rule is testable without a real window on screen
/// (`src/shell/explorer_hook/tests/picks.rs`, like
/// `src/shell/explorer_hook/window_state.rs::press_is_outside_the_pin_window`). The app moves the
/// pin itself (double-click restore, caption maximize, swap box) out from under a hand that did
/// not move; what the move uncovers is not a pick. Same rule `note_shown` applies by resetting the
/// settle/probe on a swap.
pub(super) fn the_pin_window_moved(
    before: Option<(i32, i32, i32, i32)>,
    now: Option<(i32, i32, i32, i32)>,
) -> bool {
    before != now
}
