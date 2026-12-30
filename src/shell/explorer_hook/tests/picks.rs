use super::*;

/// A negative item answer (`Some(None)`) outlives the probe tick and must be dropped by the click
/// retry before it asks again; the per-tick probe memo (`probed_at`) does not outlive its tick.
///
/// CONTRACT: `ItemResolver::remember_item` keeps a look's item box with `path: None` (folder,
/// application, non-previewable kind, or a click read before the shell caught up) as `Some(None)`
/// while the pointer stays in the box (`ItemResolver::item_under`); `forget_item` drops it so the
/// retry's lookup asks the shell again (`PinUpdateWatch::follow` retry block,
/// `src/shell/explorer_hook/pin_watch.rs`).
#[test]
fn a_negative_item_answer_outlives_the_tick_that_read_it() {
    // WHY `ItemResolver::default()`: `ItemResolver::new`
    // (`src/shell/explorer_hook/resolver.rs`) calls `rebuild_shell` ->
    // `CoCreateInstance::<IShellWindows>`, and this test has no COM apartment.
    let mut resolver = ItemResolver::default();
    let point = POINT { x: 40, y: 60 };
    let bounds = (10, 50, 400, 70);

    // An item whose look named no file (a folder, or a listing caught mid-move).
    resolver.remember_probe(point, None);
    resolver.remember_item(&PointerLook {
        path: None,
        item_bounds: Some(bounds),
        drawn_in: 0,
    });

    // The probe memo belongs to the tick that produced it; the item memo does not.
    resolver.forget_probe();
    assert!(
        resolver.probed_at(point).is_none(),
        "the tick's own answer does not outlive the tick"
    );
    assert!(
        matches!(resolver.item_under(point, 0), Some(None)),
        "but the item's negative answer does, and it is the one a retry would read"
    );

    // `forget_item` is what makes the retry's ask a real one: the shell may have caught up.
    resolver.forget_item();
    assert!(
        resolver.item_under(point, 0).is_none(),
        "so the retry reads the shell instead of the answer it is replacing"
    );

    // A positive item answer goes stale on a wheel scroll under a parked pointer: the view's screen
    // box does not move, so the pre-scroll row still answers as inside it.
    resolver.remember_item(&PointerLook {
        path: Some(std::path::PathBuf::from("one.png")),
        item_bounds: Some(bounds),
        drawn_in: 0,
    });
    assert_eq!(
        resolver.item_under(point, 0),
        Some(Some(std::path::PathBuf::from("one.png"))),
        "the pre-scroll row is what the memo answers while it stands"
    );

    // `forget_item` makes the post-scroll answer a fresh question.
    resolver.forget_item();
    assert!(
        resolver.item_under(point, 0).is_none(),
        "forgetting the item drops the stale pre-scroll row"
    );
    resolver.remember_item(&PointerLook {
        path: Some(std::path::PathBuf::from("two.png")),
        item_bounds: Some(bounds),
        drawn_in: 0,
    });
    assert_eq!(
        resolver.item_under(point, 0),
        Some(Some(std::path::PathBuf::from("two.png"))),
        "and the fresh post-scroll row is what a new look resolves"
    );
}

/// CONTRACT: `src/shell/explorer_hook/window_state.rs::click_is_over_a_listing` is
/// `over_explorer || over_our_own`: a click on this app's own pinned window reads as a click on
/// the listing it stands over (the pick reads the file at the point, not the hit-tested window); a
/// click over neither is refused.
#[test]
fn a_click_on_a_pinned_window_is_a_click_on_the_listing_under_it() {
    // WHY `over_our_own`: the pin is this app's own window standing over a listing, and
    // `WindowFromPoint` names the pin, not Explorer.
    assert!(
        click_is_over_a_listing(false, true),
        "a click on a pinned window over a listing is a click on that listing"
    );

    // Explorer's own window.
    assert!(
        click_is_over_a_listing(true, false),
        "a click on Explorer's own window is a click on a listing"
    );
    assert!(
        click_is_over_a_listing(true, true),
        "and both at once is still one"
    );

    // Neither: no listing behind the point.
    assert!(
        !click_is_over_a_listing(false, false),
        "a click on the desktop, or another program, has no listing behind it to read"
    );
}

/// CONTRACT: `src/shell/explorer_hook/window_state.rs::press_is_on_the_pin` reads a press whose
/// point is inside the pin's box (half-open,
/// `src/shell/explorer_hook/locations.rs::point_in_box`) as the pin's own, whatever
/// the hit test names.
///
/// WHY: a film's host answers `HTTRANSPARENT`, so `WindowFromPoint` over the pin names the Explorer
/// frame the pin was fitted over; read as that frame's, a press on the pin picks no file and lowers
/// the pin behind the listing (`pin_press_was_not_a_pick`). The box refuses that answer whether or
/// not a file is under the point.
#[test]
fn a_press_inside_the_pins_own_box_is_the_pins_own() {
    let pin_box = (100, 100, 400, 300);
    let inside = POINT { x: 200, y: 150 };
    let over_explorer = true;
    let over_our_own = false;

    assert!(
        press_is_a_listing(over_explorer, over_our_own, false, false, false),
        "the window read under the point is the listing's, which is what the press is read by"
    );
    assert!(
        press_is_answered(true, over_explorer, over_our_own, false),
        "and the same reading answers it, which is the lowering road"
    );

    let on_the_pin = press_is_on_the_pin(true, inside, Some(pin_box));
    assert!(on_the_pin, "and the point is inside the pin's own box");
    assert!(
        !(press_is_a_listing(over_explorer, over_our_own, false, false, false) && !on_the_pin),
        "so no file under the pin is offered to it"
    );
    assert!(
        !(press_is_answered(true, over_explorer, over_our_own, false) && !on_the_pin),
        "and nothing answers it: a press that picked nothing is not put behind the listing"
    );

    // Outside the box, no box yet (first tick), or no press: none is the pin's.
    assert!(
        !press_is_on_the_pin(true, POINT { x: 40, y: 60 }, Some(pin_box)),
        "a press outside the pin's box is not the pin's"
    );
    assert!(
        !press_is_on_the_pin(true, inside, None),
        "and a tick that has no box in hand names no press of the pin's"
    );
    assert!(
        !press_is_on_the_pin(false, inside, Some(pin_box)),
        "a tick that read no press takes nothing"
    );

    // `point_in_box` (`src/shell/explorer_hook/locations.rs`): right and bottom edges are
    // exclusive, as for every box this hook holds.
    assert!(
        !press_is_on_the_pin(true, POINT { x: 400, y: 150 }, Some(pin_box)),
        "the box's own right edge is outside it"
    );
}

/// CONTRACT: `press_is_the_pins_own_gesture(pressed, pin_moved)` (`pressed && pin_moved`;
/// `src/shell/explorer_hook/window_state.rs`) makes a press read on the tick the pin window moved
/// under an unmoved hand the pin's own gesture: neither a pick nor a no-pick, so nothing lowers it.
///
/// WHY: the pin's own gesture (resize, maximize, double-clicked picture) moves the window off the
/// hand; the hit test then names the listing the move uncovered, the point holds no file, and read
/// as that listing's the press would lower the pin behind it. The point can be outside the new pin
/// box, so `press_is_on_the_pin` cannot refuse it.
#[test]
fn a_press_on_the_tick_the_pin_moved_is_neither_a_pick_nor_a_no_pick() {
    let stood = (100, 100, 400, 300);
    let moved = (1295, 120, 2145, 1319);
    let mut watch = PinUpdateWatch::default();

    assert!(
        !watch.note_pin_box(Some(stood)),
        "the first sighting of the pin's window is not a move"
    );
    let pin_moved = watch.note_pin_box(Some(moved));
    assert!(
        pin_moved,
        "the pin's own gesture moved its window while the hand stayed where it was"
    );

    // The hand stayed; the pin moved away under it; Explorer's frame is what reads under the point.
    let point = POINT { x: 2375, y: 832 };
    let over_explorer = true;
    let over_our_own = false;
    assert!(
        !press_is_on_the_pin(true, point, watch.pin_box),
        "the point is outside the pin's box now, so the box is no help against the answer below"
    );
    assert!(
        press_is_a_listing(over_explorer, over_our_own, false, false, false),
        "the window read under the point is the listing's, which is what the press is read by"
    );
    assert!(
        press_is_answered(true, over_explorer, over_our_own, false),
        "and the same reading answers it, which is the lowering road"
    );

    let the_pins_own_press = press_is_the_pins_own_gesture(true, pin_moved);
    assert!(
        the_pins_own_press,
        "but the tick recorded the pin moving under the hand, which is the pin's own gesture"
    );
    assert!(
        !(press_is_a_listing(over_explorer, over_our_own, false, false, false)
            && !the_pins_own_press),
        "so no file under the point is offered to the pin"
    );
    assert!(
        !(press_is_answered(true, over_explorer, over_our_own, false) && !the_pins_own_press),
        "and nothing answers it: the pin is not put behind the listing the move uncovered"
    );

    // A pin that stood still, or a tick with no press, is not this gesture.
    assert!(
        !press_is_the_pins_own_gesture(true, false),
        "a press read on a tick the pin did not move is the listing's own"
    );
    assert!(
        !press_is_the_pins_own_gesture(false, true),
        "and a tick that read no press names no gesture of the pin's"
    );
}

/// CONTRACT: `press_is_the_pins_chrome(pressed, on_a_pin_button)` (`pressed && on_a_pin_button`;
/// `src/shell/explorer_hook/window_state.rs`) makes a press on one of the pin's published button
/// boxes the pin's, not a pick of the file drawn under it.
///
/// WHY: a press on the pin's caption Minimize lands on this app's own window, which the hook
/// otherwise reads as a press on the listing underneath and offers the file under the chrome on the
/// same click that minimized the pin. Boxes are built by
/// `src/ui/preview_window.rs::publish_pin_button_boxes`, published through
/// `src/app/seam.rs::publish_pin_buttons`, and read by `pin_button_covers` (caption strip plus card
/// controls); only those boxes are chrome, so media below the strip keeps the pass-through.
#[test]
fn a_press_on_the_pins_caption_button_is_not_a_pick_of_the_file_under_it() {
    // Setup: the window under the press is the pin's over a listing, and `pin_button_covers` said
    // the point is on a button.
    let over_our_own = true;
    let on_a_pin_button = true;
    let on_the_pins_chrome = press_is_the_pins_chrome(true, on_a_pin_button);

    assert!(on_the_pins_chrome, "a caption button is the pin's own");
    assert!(
        press_is_a_listing(false, over_our_own, false, false, false),
        "the same spot would otherwise be a press on the listing the pin stands over"
    );
    let picked =
        press_is_a_listing(false, over_our_own, false, false, false) && !on_the_pins_chrome;
    assert!(
        !picked,
        "and the chrome is what refuses it: no file under the button is offered to the pin"
    );

    // Media below the strip keeps the pass-through: a click on a pinned window is a click on the
    // listing underneath; only the caption buttons are the pin's (see
    // `a_click_on_a_pinned_window_is_a_click_on_the_listing_under_it`).
    let below_the_strip = press_is_the_pins_chrome(true, false);
    assert!(
        !below_the_strip,
        "a press below the buttons is not a press on the chrome"
    );
    assert!(
        press_is_a_listing(false, over_our_own, false, false, false) && !below_the_strip,
        "so a press on the pin's media is still a pick of the listing under it"
    );

    // No press: names no chrome, however the point sits.
    assert!(
        !press_is_the_pins_chrome(false, on_a_pin_button),
        "a tick with no press spends nothing"
    );
}

/// CONTRACT: `src/shell/explorer_hook/window_state.rs::press_is_a_listing` refuses a press aimed
/// at a menu popup over rows (`View ▸ Tiles`, `Sort ▸ Name`): picking a row dismisses the popup
/// without moving the hand, so the point falls on the row it covered.
///
/// Refuses three shapes, because the shell decides which tick carries the press bit:
/// `aimed_at_a_gone_window` (press destroyed the popup), `current_is_chrome` (popup still up),
/// `previous_was_chrome` (poll after it closed, point now on the listing). A press over a listing
/// with no menu under it is unchanged.
#[test]
fn a_press_through_a_dismissed_popup_is_not_a_pick() {
    assert!(
        press_is_a_listing(true, false, false, false, false),
        "a press on Explorer's own window, still there, is a pick"
    );
    assert!(
        press_is_a_listing(false, true, false, false, false),
        "and a press on a pinned window standing over the listing is one too"
    );
    assert!(
        press_is_a_listing(true, true, false, false, false),
        "and both at once is still one"
    );
    assert!(
        !press_is_a_listing(true, false, true, false, false),
        "a press that destroyed the window it landed on is a press on the popup, not the row behind it"
    );
    assert!(
        !press_is_a_listing(false, true, true, false, false),
        "and it is refused on a pinned window over the listing as well"
    );
    assert!(
        !press_is_a_listing(false, false, false, false, false),
        "a press on the desktop, or another program, has no listing behind it to read"
    );

    // GOTCHA: XAML popups hide rather than being destroyed, so `IsWindow` answers true throughout;
    // they are caught by class (`current_is_chrome`) while up, or by `previous_was_chrome` after.
    assert!(
        !press_is_a_listing(true, false, false, true, false),
        "a press read while the popup is still up is a press on the popup"
    );

    // Both chrome flags at once (current and previous window chrome) are refused too.
    assert!(
        !press_is_a_listing(true, false, false, true, true),
        "and so is the press that opened it"
    );

    // Poll after it closed: the window under the point is the listing again; only the previous
    // tick's window tells this press from a click on that row.
    assert!(
        !press_is_a_listing(true, false, false, false, true),
        "a press whose previous window was the popup is that popup's, not the row behind it"
    );
    assert!(
        !press_is_a_listing(false, true, false, false, true),
        "and it is refused over a pinned window as well"
    );

    // A previous window that was not chrome (desktop, the pin itself) is not a dismissed menu.
    assert!(
        press_is_a_listing(true, false, false, false, false),
        "a press whose previous window was merely somewhere else is a press on the listing"
    );
    assert!(
        press_is_a_listing(false, true, false, false, false),
        "and a flick from the pin back into the listing is one too"
    );

    assert!(
        !window_is_gone(None),
        "nothing to have been destroyed on the first tick of a watch"
    );
    assert!(
        !window_is_gone(Some(HWND(std::ptr::null_mut()))),
        "and a tick that named no window at all is a gap in the reading, not a window that went away"
    );
}

/// CONTRACT: `src/shell/explorer_hook/window_state.rs::press_is_answered` is
/// `pressed && over_explorer && !over_our_own && !aimed_at_a_gone_window`: every press in
/// Explorer's own window is answered, picked file or not (path bar, tab, toolbar and menus over
/// rows all mean the user is working in the listing, and a no-pick lowers the pin behind it).
///
/// Not answered: a press on this app's own window (the pin being used), one in another program (no
/// listing to answer for), one that destroyed the window it landed on (no place to go behind), or
/// a tick with no press.
#[test]
fn a_press_in_explorer_is_answered_whatever_it_named() {
    assert!(
        press_is_answered(true, true, false, false),
        "a press in Explorer's own window is answered"
    );
    assert!(
        !press_is_answered(true, false, false, false),
        "a press in another program names no listing and is left to the foreground watch"
    );
    assert!(
        !press_is_answered(true, true, true, false),
        "a press on the pin itself is the pin being used, not the listing picked"
    );
    assert!(
        !press_is_answered(true, true, false, true),
        "and a press that destroyed the window it landed on names no place to go behind"
    );
    assert!(
        !press_is_answered(false, true, false, false),
        "a tick with no press answers nothing"
    );
}

/// CONTRACT: `src/shell/explorer_hook/window_state.rs::press_is_outside_the_pin_window` is
/// `pressed && !on_pin_window`; true is published over the seam to close the card's menu
/// (`request_pin_menu_dismiss`), false (a press on the pin's own window) is not.
///
/// GOTCHA: the pin window is `WS_EX_NOACTIVATE` and holds no capture except while its own menu is
/// up (then the card takes the pointer and answers the press,
/// `src/ui/preview_window/pin_menu.rs::pinned_menu_press`); otherwise its procedure never receives
/// a press on another app, the tray, or the bubble, and the Explorer hook polls every press and is
/// the only side that can publish it. `on_pin_window` is the caller's verdict
/// (`pin_menu_dismiss_ask` counts the pin, bubble and pin-menu windows as the pin's own); the
/// preview side answers a press there itself
/// (`src/ui/preview_window/pin_menu.rs::pinned_menu_press`,
/// `src/ui/preview_window/pin_bubble.rs::bubble_menu_press`).
#[test]
fn a_press_on_another_window_is_published_but_one_on_the_pin_is_not() {
    assert!(
        press_is_outside_the_pin_window(true, false),
        "a press whose window is not the pin window is published"
    );
    assert!(
        !press_is_outside_the_pin_window(true, true),
        "a press on the pin window is not"
    );
    assert!(
        !press_is_outside_the_pin_window(false, false),
        "and a tick with no press publishes nothing"
    );
}

/// CONTRACT: `src/shell/explorer_hook/window_state.rs::pin_menu_dismiss_ask(clicked,
/// tick_pointer)` judges the press against the pointer reading the tick opened with, never a later
/// reading in the same tick: the first press on a window activates it, and two readings in one tick
/// can name different windows.
///
/// A missing reading (`None`) is not the pin's own, so a press under it is still published; a tick
/// with no press publishes nothing whatever the window. `preview_window_is_at` needs a real
/// viewer-process window, so the pin-window case is tested through the rule with `on_pin_window`
/// handed in (`a_press_on_another_window_is_published_but_one_on_the_pin_is_not`); the bubble and
/// pin-menu slot handles are testable here.
#[test]
fn the_dismissal_verdict_answers_from_the_ticks_opening_pointer_read() {
    let foreign = PointerTick {
        point: POINT { x: 12, y: 34 },
        dpi: 96,
        // Some other app's window: no test has the viewer's preview window up, so
        // `preview_window_is_at` answers false for any handle a test can name.
        window: HWND(std::ptr::dangling_mut()),
    };

    assert!(
        pin_menu_dismiss_ask(true, Some(&foreign)),
        "a press whose tick read another window is published"
    );
    assert!(
        pin_menu_dismiss_ask(true, None),
        "a press whose tick read no pointer at all is not a press on the pin window"
    );
    assert!(
        !pin_menu_dismiss_ask(false, Some(&foreign)),
        "a tick with no press publishes nothing, whichever window its reading named"
    );
    assert!(
        !pin_menu_dismiss_ask(false, None),
        "and neither does one that pressed nothing and read no pointer"
    );
}

/// Test guard for the process-wide bubble handle slot: stores `hwnd` into
/// `src/app/seam.rs::PIN_BUBBLE_HWND` and resets it to 0 on drop (also on panic).
struct BubbleHwndPutBack;

impl BubbleHwndPutBack {
    fn put(hwnd: HWND) -> Self {
        crate::app::seam::PIN_BUBBLE_HWND
            .store(hwnd.0 as isize, std::sync::atomic::Ordering::SeqCst);
        Self
    }
}

impl Drop for BubbleHwndPutBack {
    fn drop(&mut self) {
        crate::app::seam::PIN_BUBBLE_HWND.store(0, std::sync::atomic::Ordering::SeqCst);
    }
}

/// CONTRACT: a press on the bubble window is the pin's own, not published (`bubble_window_is_at`
/// makes `pin_menu_dismiss_ask` false): a collapsed pin leaves only the bubble on screen, and the
/// bubble's own procedure answers the press
/// (`src/ui/preview_window/pin_bubble.rs::bubble_menu_press`).
///
/// The bubble carries its menu in the bubble window itself (it grows down to hold the panel, see
/// `src/ui/preview_window/pin_bubble.rs::open_bubble_menu`), so the bubble handle is also one of
/// the pin's own menu
/// panels for `window_is_menu_popup_chrome` / `press_is_on_the_pins_own_menu`: a press on a row
/// lands on the bubble while the panel is up, and on the listing the panel covered on the tick
/// after; both ticks must read as the menu's press or the press becomes a click on the file behind
/// it. Its handle lives in the `PIN_BUBBLE_HWND` slot, so a test can put it in the reading.
#[test]
fn a_press_on_the_bubble_is_the_pins_own_and_is_not_published() {
    // Process-wide slot: `BubbleHwndPutBack::drop` resets it to 0 even on panic, so no handle is
    // left for later readers.
    let _put_back = BubbleHwndPutBack::put(HWND(0x2000 as *mut _));
    let on_bubble = PointerTick {
        point: POINT { x: 12, y: 34 },
        dpi: 96,
        window: HWND(0x2000 as *mut _),
    };
    let elsewhere = PointerTick {
        point: POINT { x: 12, y: 34 },
        dpi: 96,
        window: HWND(0x3000 as *mut _),
    };

    assert!(
        !pin_menu_dismiss_ask(true, Some(&on_bubble)),
        "a press on the bubble is a press on the pin's own window"
    );
    assert!(
        pin_menu_dismiss_ask(true, Some(&elsewhere)),
        "and one on anything else is still the press that puts the menu away"
    );

    assert!(
        window_is_menu_popup_chrome(HWND(0x2000 as *mut _)),
        "a press on the bubble's menu is a press on the pin's own chrome"
    );
    assert!(
        press_is_on_the_pins_own_menu(HWND(0x2000 as *mut _)),
        "and it spends the rest of the hand rather than leaving it as a hover of the file"
    );
    assert!(
        !window_is_menu_popup_chrome(HWND(0x3000 as *mut _)),
        "while a window the slot does not hold is read by its class as it always was"
    );
    assert!(
        !press_is_a_listing(
            true,
            false,
            false,
            false,
            window_is_menu_popup_chrome(HWND(0x2000 as *mut _))
        ),
        "and the tick after the bubble's menu closed is that menu's press, not a click on the file"
    );
}

/// Test guard for the process-wide pin-menu handle slot: stores `hwnd` into
/// `src/app/seam.rs::PIN_MENU_HWND` and resets it to 0 on drop (also on panic).
struct PinMenuHwndPutBack;

impl PinMenuHwndPutBack {
    fn put(hwnd: HWND) -> Self {
        crate::app::seam::PIN_MENU_HWND.store(hwnd.0 as isize, std::sync::atomic::Ordering::SeqCst);
        Self
    }
}

impl Drop for PinMenuHwndPutBack {
    fn drop(&mut self) {
        crate::app::seam::PIN_MENU_HWND.store(0, std::sync::atomic::Ordering::SeqCst);
    }
}

/// CONTRACT: a press on the pin menu window is the pin's own, not published
/// (`pin_menu_window_is_at` makes `pin_menu_dismiss_ask` false). The panel is held inside the
/// display work area (`src/text/pin_chrome/menu.rs::menu_popup_from_point`), so near the
/// bottom/right edge it clamps and can sit under the cursor.
/// NOTE: the menu window takes no input itself; the card holds the pointer while the menu is up
/// and its procedure answers the press (`src/ui/preview_window/pin_menu.rs::pinned_menu_press`).
#[test]
fn a_press_on_the_pin_menu_is_the_pins_own_and_is_not_published() {
    let _put_back = PinMenuHwndPutBack::put(HWND(0x4000 as *mut _));
    let on_pin_menu = PointerTick {
        point: POINT { x: 12, y: 34 },
        dpi: 96,
        window: HWND(0x4000 as *mut _),
    };
    let elsewhere = PointerTick {
        point: POINT { x: 12, y: 34 },
        dpi: 96,
        window: HWND(0x3000 as *mut _),
    };

    assert!(
        !pin_menu_dismiss_ask(true, Some(&on_pin_menu)),
        "a press on the pin menu itself is a press on the pin's own window"
    );
    assert!(
        pin_menu_dismiss_ask(true, Some(&elsewhere)),
        "and one on anything else is still the press that puts the menu away"
    );
    assert!(
        pin_menu_window_is_at(HWND(0x4000 as *mut _)),
        "the slot recognizes the pin menu window"
    );
    assert!(
        !pin_menu_window_is_at(HWND(0x3000 as *mut _)),
        "while a window the slot does not hold is not the pin menu"
    );
    assert!(
        is_our_own_window(HWND(0x4000 as *mut _)),
        "the pin menu window is our own window"
    );
    assert!(
        press_is_on_the_pins_menu(false, true, HWND(0x4000 as *mut _), None),
        "a press on the menu window is the pin's own menu press"
    );
    assert!(
        press_is_on_the_pins_menu(true, true, HWND(0x3000 as *mut _), None),
        "a press recorded by take_pin_menu_pressed is the pin's own menu press even if the window is gone"
    );
}

/// CONTRACT: `src/shell/explorer_hook/probe_trace.rs::pointer_moved_off_the_hovered_item` is
/// `preview_active && !pointer_hold && !pointer_on_the_item`: leaving the item box counts as moved
/// however small the distance.
///
/// WHY: the move threshold is coarse jitter tolerance, so crossing to the next row could leave the
/// old preview on screen. Not a move: no preview on screen (`preview_active` false) and a pointer
/// in the preview's hold regions (`pointer_hold`: text preview, engine page, waiting spinner).
#[test]
fn a_pointer_off_the_hovered_item_has_moved() {
    assert!(
        pointer_moved_off_the_hovered_item(true, false, false),
        "a pointer outside the item the preview is about has left it"
    );
    assert!(
        !pointer_moved_off_the_hovered_item(true, false, true),
        "a pointer still inside it has not"
    );
    assert!(
        !pointer_moved_off_the_hovered_item(false, false, false),
        "and nothing is on screen for a pointer to have left"
    );
    assert!(
        !pointer_moved_off_the_hovered_item(true, true, false),
        "nor is a pointer the preview itself holds one that has left it"
    );
}

/// CONTRACT: `src/shell/explorer_hook/probe_trace.rs::read_failure_is_the_same_item` is true iff
/// `hover_box` is `Some`, `published_box == hover_box`, and `point` is inside `hover_box`
/// (half-open).
///
/// WHY: a look returning no file is either a failed read of the same item (keep the preview and ask
/// again) or a pointer moved onto an item with no preview of its own (application, folder: the old
/// preview goes). No hover box holds nothing back; a box no longer holding the pointer is not the
/// same item.
#[test]
fn a_read_that_failed_is_told_from_an_item_with_no_preview() {
    let item = (100, 200, 400, 220);
    let application = (100, 220, 400, 240);
    let inside = POINT { x: 150, y: 210 };
    let next_row = POINT { x: 150, y: 230 };

    assert!(
        read_failure_is_the_same_item(Some(item), Some(item), inside),
        "the same item, still under the pointer, is a read that failed"
    );
    assert!(
        !read_failure_is_the_same_item(Some(item), Some(application), next_row),
        "another item is another box, and the preview of the file that was left goes"
    );
    assert!(
        !read_failure_is_the_same_item(Some(item), Some(item), next_row),
        "nor is a box the pointer has left one it is still on"
    );
    assert!(
        !read_failure_is_the_same_item(None, Some(item), inside),
        "a hover that noted no box of its own holds nothing back"
    );
    assert!(
        !read_failure_is_the_same_item(Some(item), None, inside),
        "and a look that published no box is not a look at the same item"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::note_place` returns true only
/// when the watch's place was known and changed (`hover_location_changed`: folder, search root,
/// URL or view handle differs, where both looks answered that fact); the first `Some` baselines and
/// returns false, and `None` clears the place and returns false.
///
/// WHY: another folder, another tab/view handle on the same folder, or another window lands the
/// focus without a key walk; if read as a pick the pin would follow the user's navigation.
#[test]
fn a_focus_item_landed_in_another_place_is_a_baseline() {
    let view = |url: &str, hwnd: isize| HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some(url.to_string()),
        view_hwnd: Some(hwnd),
    };
    let mut watch = PinUpdateWatch::default();

    assert!(
        !watch.note_place(Some(view("file:///D:/Pictures", 0x1234))),
        "the place the watch is shown the focus in first is the one it begins from"
    );
    assert!(
        !watch.note_place(Some(view("file:///D:/Pictures", 0x1234))),
        "and the same place again is the watch's own: a key moved the focus within it"
    );
    assert!(
        watch.note_place(Some(view("file:///D:/Videos", 0x1234))),
        "another folder is another place"
    );
    assert!(
        watch.note_place(Some(view("file:///D:/Videos", 0x5678))),
        "and another tab of the same window is one too"
    );
    assert!(
        watch.note_place(Some(view("file:///D:/Music", 0x9abc))),
        "as is another window showing another folder"
    );
    assert!(
        !watch.note_place(None),
        "a look that answered nothing is not a place that changed"
    );
    assert!(
        watch.place.is_none(),
        "and it takes the baseline with it: the item has moved, so the place in hand is the one it
         moved out of, and the first read since the listing was replaced must not be compared with
         the listing that has been left"
    );
    assert!(
        !watch.note_place(Some(view("file:///D:/Music", 0x9abc))),
        "and with no place in hand the next read establishes one"
    );
    assert!(
        watch.note_place(Some(view("file:///D:/Pictures", 0x1234))),
        "which is then compared with, so a listing that moved is still told from one that stayed"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::focus_moved_by_key` is true
/// iff `walk_at` is within `KEYBOARD_FOCUS_INPUT_GRACE_MS` (500 ms, inclusive) of `now`.
///
/// `note_focus_move` stamps `walk_at` on `walked_by_key`, then clears it on
/// `moved_otherwise || clicked`: Enter, Delete, click, shortcut, Tab, and any modifier-held chord
/// move focus without walking the listing (`FocusMoveInput`,
/// `src/shell/explorer_hook/input.rs`). WHY the witness: the place cannot decide alone — an item
/// with no `drawn_in` falls back to the frame's remembered view.
#[test]
fn a_focus_moved_by_anything_but_a_key_walking_is_not_a_pick() {
    let walking = FocusMoveInput {
        walked_by_key: true,
        ..Default::default()
    };
    let command = FocusMoveInput {
        moved_otherwise: true,
        ..Default::default()
    };
    let click = FocusMoveInput {
        clicked: true,
        ..Default::default()
    };
    let started = Instant::now();
    let mut watch = PinUpdateWatch::default();

    assert!(
        !watch.focus_moved_by_key(started),
        "a watch that has seen nothing has no witness to give"
    );

    watch.note_focus_move(walking, started);
    assert!(
        watch.focus_moved_by_key(started),
        "a key walking the listing is the witness"
    );
    assert!(
        watch.focus_moved_by_key(started + Duration::from_millis(KEYBOARD_FOCUS_INPUT_GRACE_MS)),
        "and it stands while a key is given to have moved something"
    );
    assert!(
        !watch
            .focus_moved_by_key(started + Duration::from_millis(KEYBOARD_FOCUS_INPUT_GRACE_MS + 1)),
        "but no longer: a witness nothing made good on is not the key's"
    );

    // A held key re-stamps `walk_at` every tick: the witness lasts as long as the walk.
    watch.note_focus_move(walking, started + Duration::from_millis(1000));
    watch.note_focus_move(walking, started + Duration::from_millis(1030));
    assert!(watch.focus_moved_by_key(started + Duration::from_millis(1040)));

    // `note_focus_move` clears `walk_at` on anything but a walk: an arrow before the Enter that
    // opens a folder is not Enter's witness, nor is a chord key.
    watch.note_focus_move(command, started + Duration::from_millis(1100));
    assert!(
        !watch.focus_moved_by_key(started + Duration::from_millis(1110)),
        "an Enter, a shortcut or a modifier-held key is not a walk"
    );
    watch.note_focus_move(click, started + Duration::from_millis(1200));
    assert!(
        !watch.focus_moved_by_key(started + Duration::from_millis(1210)),
        "and neither is a click, which is the pointer acting on the view"
    );
    watch.note_focus_move(walking, started + Duration::from_millis(1300));
    watch.note_focus_move(
        FocusMoveInput {
            walked_by_key: true,
            moved_otherwise: true,
            clicked: false,
        },
        started + Duration::from_millis(1350),
    );
    assert!(
        !watch.focus_moved_by_key(started + Duration::from_millis(1360)),
        "a key pressed with a modifier down is a command, not a walk"
    );
}

/// CONTRACT: the first user selection after a folder change is a pick even when the folder change
/// itself was read with no place: `focus_pick(None, ..., now)` calls `note_place(None)` (clears
/// `place`, returns false) and returns false while no key walk witness is live. The next
/// `focus_pick(Some(place), known, now)` records the place as a fresh baseline (`note_place`
/// returns false) and returns true if a key walk witness is live — that read is the pick.
///
/// WHY: a view mid-navigation describes no place, so the landing on the new folder's first item
/// arrives with `place == None`. Keeping the old folder's `place` made the user's first key press
/// compare against the folder left and read as a move — one selection swallowed per folder change.
#[test]
fn the_first_selection_after_a_folder_change_is_a_pick() {
    let here = |url: &str| HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some(url.to_string()),
        view_hwnd: Some(0x1234),
    };
    let started = Instant::now();

    // Watch settled on a listing: an item the keyboard is on, in a place of its own.
    let mut watch = PinUpdateWatch {
        focused: Some(FocusedItemKey {
            name: "notes.txt".to_string(),
            rect: (0, 100, 200, 120),
        }),
        ..PinUpdateWatch::default()
    };
    watch.note_place(Some(here("file:///D:/Notes")));

    // Double-click opens the folder: focus lands on its first item with no readable place (a view
    // mid-navigation describes nothing).
    watch.note_focus_move(
        FocusMoveInput {
            clicked: true,
            ..Default::default()
        },
        started,
    );
    watch.focused = Some(FocusedItemKey {
        name: "one.txt".to_string(),
        rect: (0, 120, 200, 140),
    });
    assert!(
        !watch.focus_pick(None, true, started),
        "the folder change is not a pick, and the place it moved out of is not kept"
    );

    // User's first arrow key: the place answers again (established as a baseline) and the live walk
    // makes this the pick, not the folder change.
    watch.note_focus_move(
        FocusMoveInput {
            walked_by_key: true,
            ..Default::default()
        },
        started + Duration::from_millis(400),
    );
    watch.focused = Some(FocusedItemKey {
        name: "two.txt".to_string(),
        rect: (0, 140, 200, 160),
    });
    assert!(
        watch.focus_pick(
            Some(here("file:///D:/Notes/2026")),
            true,
            started + Duration::from_millis(420)
        ),
        "the first selection after the folder change is the user's own pick"
    );

    // Second key: `place` is now the listing being walked, not the folder before it.
    watch.note_focus_move(
        FocusMoveInput {
            walked_by_key: true,
            ..Default::default()
        },
        started + Duration::from_millis(800),
    );
    assert!(
        watch.focus_pick(
            Some(here("file:///D:/Notes/2026")),
            true,
            started + Duration::from_millis(820)
        ),
        "and a second key in the same listing is a pick too"
    );

    // The place rule still holds: a changed place under a key walk is a move, not a pick.
    let mut moved_under_a_key = PinUpdateWatch {
        focused: Some(FocusedItemKey {
            name: "one.txt".to_string(),
            rect: (0, 120, 200, 140),
        }),
        place: Some(here("file:///D:/Notes/2026")),
        ..PinUpdateWatch::default()
    };
    moved_under_a_key.note_focus_move(
        FocusMoveInput {
            walked_by_key: true,
            ..Default::default()
        },
        started,
    );
    assert!(
        !moved_under_a_key.focus_pick(Some(here("file:///D:/Notes/2027")), true, started),
        "a listing that changed where a key walked it is still a move and not a pick"
    );

    // No live witness (moved without a walk): no pick, with or without a place.
    watch.note_focus_move(
        FocusMoveInput {
            moved_otherwise: true,
            ..Default::default()
        },
        started + Duration::from_millis(900),
    );
    assert!(
        !watch.focus_pick(None, true, started + Duration::from_millis(920)),
        "a focus that moved with no key behind it is nobody's pick"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::answer_click` with a fresh
/// click (`clicked`) on the already-shown file re-arms `pending` with the new `at` and `point` but
/// carries the previous `pending.place` forward — it never re-reads the place.
///
/// WHY: the press bit is spent the moment the button goes down, so the tick that sees the click is
/// after it and the view now answers for the retry. Re-reading the place at re-arm would set
/// `pending.place` to the post-click listing, so `click_place_changed` could not see a listing
/// change between re-arm and retry (only `PIN_CLICK_RETRY_MS` expiry would release the hold).
#[test]
fn a_second_click_on_the_file_the_pin_shows_keeps_the_place_the_first_was_made_in() {
    let here = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let showing = Path::new("D:/Pictures/one.png");
    let mut watch = PinUpdateWatch {
        pending: Some(PendingClick {
            at: Instant::now(),
            point: POINT { x: 10, y: 20 },
            place: Some(here.clone()),
        }),
        ..Default::default()
    };
    let first_at = watch.pending.as_ref().expect("a held click").at;

    // Second click on the shown file: re-arms rather than releases. WHY an explicit `later`:
    // `Instant` granularity makes two `Instant::now()` reads in one test possibly equal.
    let later = first_at + Duration::from_millis(1);
    watch.answer_click(showing, showing, true, later, POINT { x: 30, y: 40 });

    let held = watch.pending.as_ref().expect("the click is re-armed");
    let carried = held.place.as_ref().expect("the place is carried forward");
    assert!(
        !hover_location_changed(carried, &here),
        "the listing the first click was made in is carried forward, not re-read"
    );
    assert_eq!(
        held.at, later,
        "and the hold's own clock moves on to the tick that saw the click, which is what arms the retry"
    );
    assert_eq!(
        (held.point.x, held.point.y),
        (30, 40),
        "while the point the retry looks the file up under is the new one"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::note_shown` on a swap
/// (previous `showing` was `Some`) keeps the listing/hand state (`focused`, `place`, `arrived`,
/// `focused_listing_item`, `press_on_no_item`, all selection state, `walk_at`) and resets only the
/// pointer-window readings (`pointer`, `window`, `pin_box`, `settled_at`, `probed`, `pending`,
/// `press_point`).
///
/// WHY: the kept state belongs to the listing, not the pin; forgetting it made the first selection
/// after a swap read as a baseline instead of a pick.
#[test]
fn a_swap_carries_the_keyboard_baseline_forward() {
    let here = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let item = |name: &str, top: i32| FocusedItemKey {
        name: name.to_string(),
        rect: (0, top, 200, top + 20),
    };
    let mut watch = PinUpdateWatch::default();

    // Take-up begins from nothing: what is on the keyboard when a pin comes up is a baseline, not
    // a choice.
    watch.note_shown(Path::new("D:/Pictures/one.png"));
    assert!(
        watch.focused.is_none() && watch.place.is_none() && !watch.arrived,
        "a watch that has not watched anything holds no baseline to keep"
    );

    // Fill listing/hand state: focused item, place, arrived, key walk, selection-event ticket, and
    // a held click (all listing/hand state except the click).
    watch.focused = Some(item("one.png", 100));
    watch.note_place(Some(here.clone()));
    watch.arrived = true;
    watch.walk_at = Some(Instant::now());
    watch.sel_event_ticket = Some(4);
    watch.pending = Some(PendingClick {
        at: Instant::now(),
        point: POINT { x: 120, y: 240 },
        place: None,
    });

    // Swap: pointer-window readings go, listing/hand state stays.
    watch.note_shown(Path::new("D:/Pictures/two.png"));
    assert_eq!(
        watch.showing.as_deref(),
        Some(Path::new("D:/Pictures/two.png")),
        "and is measured against the file the pin has now"
    );
    assert_eq!(
        watch.focused.as_ref().map(|key| key.name.as_str()),
        Some("one.png"),
        "the item the keyboard is on belongs to the listing, not to the file the pin shows"
    );
    assert_eq!(
        watch.place.as_ref().and_then(|place| place.view_hwnd),
        Some(0x1234),
        "and so does the place it was read in, which is what tells a move from a landing"
    );
    assert!(
        watch.arrived,
        "a window that has moved is not a hand that has not come"
    );
    assert!(
        watch.walk_at.is_some(),
        "the key that walked the listing belongs to the listing, not to the file the pin shows"
    );
    assert_eq!(
        watch.sel_event_ticket,
        Some(4),
        "and so does the selection event the listing reported"
    );
    assert!(
        watch.pointer.is_none() && watch.settled_at.is_none() && !watch.probed,
        "the settle and the probe were measured against a window that has since moved"
    );
    assert!(
        watch.pending.is_none(),
        "and a click held for a retry was measured against the showing before this one"
    );

    // The next focused item differs from the kept baseline (`FocusedItemKey` derives `PartialEq`
    // over `name` + `rect`, `src/shell/explorer_hook/focus_items.rs`), so it is a change — a pick,
    // not a baseline.
    assert_ne!(
        watch.focused.as_ref().map(|key| (&key.name, key.rect)),
        Some((&"two.png".to_string(), (0, 120, 200, 140))),
        "the first selection after the swap is a different item from the one before it"
    );
}

/// CONTRACT: a take-up (previous `showing` was `None`; `PinUpdateWatch::follow` resets the watch to
/// `Self::default()` while no pin is up) begins from nothing whatever the listing had on the
/// keyboard: `focused`, `place`, `arrived`, `pending`, selection state and `walk_at` all clear.
#[test]
fn a_pin_taken_up_begins_from_nothing() {
    let mut watch = PinUpdateWatch {
        focused: Some(FocusedItemKey {
            name: "one.png".to_string(),
            rect: (0, 100, 200, 120),
        }),
        place: Some(HoverLocation {
            folder: None,
            search_root: None,
            location_url: Some("file:///D:/Pictures".to_string()),
            view_hwnd: Some(0x1234),
        }),
        arrived: true,
        ..PinUpdateWatch::default()
    };
    watch.note_shown(Path::new("D:/Pictures/one.png"));

    // First pin taken down, a new one taken up: `follow` reset the watch while `showing` was None,
    // so `note_shown` is a take-up.
    watch = PinUpdateWatch::default();
    // A held click left over from the old pin goes with the take-up: it was measured against a
    // window that is not there now.
    watch.pending = Some(PendingClick {
        at: Instant::now(),
        point: POINT { x: 40, y: 60 },
        place: None,
    });
    // Selection state goes too: it was read in a listing this pin does not stand over.
    watch.sel_place = Some(HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Videos".to_string()),
        view_hwnd: Some(0x1234),
    });
    watch.sel_selected = Some(std::path::PathBuf::from("D:/Videos/clip.mp4"));
    watch.note_shown(Path::new("D:/Videos/clip.mp4"));

    assert!(
        watch.focused.is_none() && watch.place.is_none() && !watch.arrived,
        "what is on the keyboard when a pin comes up is a baseline, not a choice"
    );
    assert!(
        watch.pending.is_none(),
        "and a click held for a retry was held against the pin before this one"
    );
    assert!(
        watch.sel_place.is_none() && watch.sel_selected.is_none(),
        "and the selection the listing held went with the pin before this one"
    );
    assert_eq!(
        watch.showing.as_deref(),
        Some(Path::new("D:/Videos/clip.mp4"))
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::note_pin_box` on a real move
/// (previous box known and `the_pin_window_moved`) clears `pending`, `pointer`, `settled_at` and
/// `probed`, and keeps `arrived`, `press_point` and the listing baselines.
///
/// WHY: a click hold, settle and probe were measured against the old window; what the moved pin
/// uncovers under an unmoved hand is a file the hand never chose.
#[test]
fn a_pin_that_moves_under_the_hand_gives_up_the_click_it_is_holding() {
    let stood = (100, 120, 500, 400);
    let moved = (600, 300, 900, 500);
    let mut watch = PinUpdateWatch::default();

    // First box reading is a baseline (`known` false): a new pin has nothing to have moved from.
    assert!(
        !watch.note_pin_box(Some(stood)),
        "the first sighting of the pin's window is not a move"
    );
    assert!(
        !watch.note_pin_box(Some(stood)),
        "and a window that stands still has not moved"
    );

    // State measured against the old window: held click, arrived, probe, settle, booked press.
    watch.pending = Some(PendingClick {
        at: Instant::now(),
        point: POINT { x: 120, y: 140 },
        place: None,
    });
    watch.arrived = true;
    watch.probed = true;
    watch.settled_at = Some(Instant::now());
    watch.press_point = Some((POINT { x: 120, y: 140 }, Instant::now()));

    // Double-click restore moves the window while the hand stays put: a move.
    assert!(
        watch.note_pin_box(Some(moved)),
        "the pin's own window under a hand nobody moved has moved"
    );
    assert!(
        watch.pending.is_none(),
        "so the click held for a retry goes with it: it was made against a window that is not there now"
    );
    assert!(
        !watch.probed && watch.settled_at.is_none(),
        "and so do the settle and the probe, which were measured against the same window"
    );
    assert!(
        watch.arrived,
        "while what the hand has done is the hand's and not the window's"
    );
    assert!(
        watch.press_point.is_some(),
        "and the press the move itself was asked by stays booked: the pair's second press is still the gesture's other half rather than a pick of its own"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::the_pin_window_moved(before, now)` is
/// `before != now`: `None -> Some` and `Some -> None` both count as moved (an unreadable box is a
/// reading, not an absent answer; while a pin is up the window is expected to stand), and
/// `None -> None` is not moved.
///
/// Callers: `PinUpdateWatch::note_pin_box` (first reading guarded as a baseline) and the offer-time
/// re-check in `PinUpdateWatch::offer`.
#[test]
fn a_pin_window_that_is_not_where_it_was_has_moved() {
    let stood = (100, 120, 500, 400);
    let elsewhere = (600, 300, 900, 500);

    assert!(
        !the_pin_window_moved(Some(stood), Some(stood)),
        "a window that is where it was has not moved"
    );
    assert!(
        the_pin_window_moved(Some(stood), Some(elsewhere)),
        "a window standing in another box has"
    );
    assert!(
        the_pin_window_moved(Some(stood), None),
        "and one that has gone is not where it was"
    );
    assert!(
        the_pin_window_moved(None, Some(stood)),
        "and one that has appeared is not either"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::press_is_a_pick` refuses the
/// second (and third) press of a gesture at the same spot within `double_click_ms()`, so the pin
/// keeps the file it was showing.
///
/// WHY: a press reads whatever is under the pointer, and a double-click that opens a folder leaves
/// the new listing drawn exactly where the hand was; the second press would pick a file the user
/// never travelled to. The place cannot tell them apart (the folder already changed), the hand can
/// (a different row means it moved > `threshold` px).
/// NOTE: asserted on the rule, not the swap (which needs a pin and a shell); downstream is
/// `PinUpdateWatch::offer`.
#[test]
fn the_second_press_of_a_double_click_is_not_a_pick() {
    let tolerance = KeyboardPointerPause::default().move_threshold_px(false, 96);
    let on_the_folder = POINT { x: 400, y: 300 };
    // The new folder's listing drew a row under the hand, in the same place.
    let on_the_new_listing = POINT { x: 402, y: 301 };
    // Presses a moment apart; the clock is driven, not waited on, so the assertion does not depend
    // on machine speed.
    let started = Instant::now();
    let second = started + Duration::from_millis(1);
    let third = second + Duration::from_millis(1);

    let mut watch = PinUpdateWatch::default();

    // First press on the folder: a pick (`offer` declines it — folders are not previewable).
    assert!(
        watch.press_is_a_pick(on_the_folder, tolerance, started),
        "the first press of a double-click is a pick of its own"
    );

    // Second press, same gesture, on the row the new folder drew under the hand.
    assert!(
        !watch.press_is_a_pick(on_the_new_listing, tolerance, second),
        "a press the hand has not moved for, inside the gesture's own window, is the other half of \
         that gesture and not a pick"
    );

    // Third press: still one gesture, refused even though the second booked a new press point.
    assert!(
        !watch.press_is_a_pick(on_the_new_listing, tolerance, third),
        "a triple-click is one gesture too"
    );

    // A click on another row is a pick however soon the previous click was.
    let mut moved = PinUpdateWatch::default();
    assert!(moved.press_is_a_pick(on_the_folder, tolerance, started));
    assert!(
        moved.press_is_a_pick(POINT { x: 40, y: 140 }, tolerance, second),
        "a click on another row is a file the hand travelled to"
    );

    // First press a watch sees (`press_point` None): a pick; no gesture to be the other half of.
    assert!(
        PinUpdateWatch::default().press_is_a_pick(on_the_folder, tolerance, started),
        "the first press a watch sees is a pick"
    );
}

/// CONTRACT: a same-spot press is the other half of a gesture only while inside the machine's
/// double-click window (`now - at > double_click_ms()` means past it); a click at the same spot
/// after the window is a pick.
///
/// WHY: a double-click opens a folder under an unmoved hand and the new listing draws a row on the
/// same pixel; with spot alone deciding, that click is refused as a gesture's third press forever,
/// so the preview never follows the first file clicked in the newly opened folder.
#[test]
fn a_click_the_hand_has_not_moved_for_is_a_pick_once_the_gesture_is_over() {
    let tolerance = KeyboardPointerPause::default().move_threshold_px(false, 96);
    let on_the_folder = POINT { x: 400, y: 300 };
    // The new folder's listing drew a row under the hand, in the same place.
    let on_the_new_listing = POINT { x: 402, y: 301 };
    let started = Instant::now();
    let second_press = started + Duration::from_millis(1);

    let mut watch = PinUpdateWatch::default();

    // The double-click that opened the folder: the folder, and then the gesture's second half.
    assert!(
        watch.press_is_a_pick(on_the_folder, tolerance, started),
        "the first press of a double-click is a pick of its own"
    );
    assert!(
        !watch.press_is_a_pick(on_the_new_listing, tolerance, second_press),
        "and the second press of it is the other half of that same gesture"
    );

    // Later click on the file the new folder drew under the hand: a gesture of its own, 1 ms past
    // this machine's double-click window (`double_click_ms()`, measured from the press before it).
    assert!(
        watch.press_is_a_pick(
            on_the_new_listing,
            tolerance,
            second_press + Duration::from_millis(double_click_ms() + 1)
        ),
        "a click outside the double-click's own window is a pick, and not the third press of a \
         gesture that ended when the hand let the mouse button alone"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::answer_click` holds a click
/// (fresh `clicked`, or a retry with `pending` already set) while the resolved file is the one the
/// pin already shows (`same_path`), and clears the hold on any other file.
///
/// WHY: Explorer caught mid-click answers with the shown file, so the click must be held to be
/// asked again (`offer` declines the shown file silently). The retry leaves `at` untouched (the
/// hold window is measured from the click); a hover on the shown file arms nothing.
#[test]
fn a_click_the_pin_already_shows_is_not_an_answer_to_that_click() {
    let showing = Path::new("D:/Pictures/one.png");
    let clicked_at = Instant::now();
    let point = POINT { x: 300, y: 180 };
    let mut watch = PinUpdateWatch::default();

    // Click tick: the listing caught mid-click answers with the shown file, which `offer` declines
    // in silence; hold the click so the retry can ask again.
    watch.answer_click(showing, showing, true, clicked_at, point);
    assert_eq!(
        watch.pending.as_ref().map(|held| held.at),
        Some(clicked_at),
        "the click is held from the tick it was read on, not dropped"
    );
    assert_eq!(
        watch.pending.as_ref().map(|held| held.point),
        Some(point),
        "against the spot the hand clicked at, which is what a moved hand is told from"
    );

    // Retry: same shown answer; hold survives with `at` unchanged. WHY: re-arming here would slide
    // the window every tick and hold a spent click as long as the hand stayed still.
    let retried_at = clicked_at + Duration::from_millis(120);
    watch.answer_click(showing, showing, false, retried_at, point);
    assert_eq!(
        watch.pending.as_ref().map(|held| held.at),
        Some(clicked_at),
        "and the hold is still the one the click took out, with its own clock"
    );

    // Case is not a difference: `same_path` (`src/shell/explorer_hook/locations.rs`) folds ASCII
    // case, so a listing spelling the name its own way still answers with the file on screen.
    watch.answer_click(
        Path::new("d:/pictures/ONE.PNG"),
        showing,
        false,
        retried_at,
        point,
    );
    assert!(
        watch.pending.is_some(),
        "and a spelling is not a different file"
    );

    // Shell caught up with the clicked file: a non-shown path clears the hold.
    watch.answer_click(
        Path::new("D:/Pictures/two.png"),
        showing,
        false,
        retried_at,
        point,
    );
    assert!(
        watch.pending.is_none(),
        "a file the pin is not showing ends the hold"
    );

    // Includes a non-previewable file (e.g. an archive): Explorer selected it, nothing can be
    // shown, and holding would re-ask the same question without swapping.
    watch.pending = Some(PendingClick {
        at: clicked_at,
        point,
        place: None,
    });
    watch.answer_click(
        Path::new("D:/Pictures/archive.7z"),
        showing,
        false,
        retried_at,
        point,
    );
    assert!(
        watch.pending.is_none(),
        "and so does a file this app has nothing to show for"
    );

    // Hover (no click, no pending) on the shown file arms nothing: the hand asked for nothing.
    watch.answer_click(showing, showing, false, retried_at, point);
    assert!(
        watch.pending.is_none(),
        "a hover on the file already shown arms no click"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::click_picked_item` is true
/// only while `pending` exists, `now - pending.at <= PIN_CLICK_RETRY_MS` (500 ms), `pending.point`
/// is inside the item box (half-open `point_in_box`), and both `pending.place` and the current
/// `place` are `Some` and unchanged (`hover_location_changed` false).
///
/// WHY: Explorer gives the clicked item keyboard focus; a folder change puts a new item under the
/// hand in the same box, so the place is what tells the click's item from the new listing's.
#[test]
fn a_focus_change_is_a_click_pick_only_where_that_click_was_made() {
    let now = Instant::now();
    let clicked_in = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let under_the_click = (100, 230, 480, 250);

    let watch = PinUpdateWatch {
        pending: Some(PendingClick {
            at: now,
            point: POINT { x: 300, y: 240 },
            place: Some(clicked_in.clone()),
        }),
        ..PinUpdateWatch::default()
    };

    assert!(
        watch.click_picked_item(under_the_click, Some(&clicked_in), now),
        "the item under the click, in the place the click was made in, is what that click picked"
    );

    // Folder change: the fresh listing draws an item in the same box; the place tells.
    let elsewhere = HoverLocation {
        location_url: Some("file:///D:/Pictures/2024".to_string()),
        ..clicked_in.clone()
    };
    assert!(
        !watch.click_picked_item(under_the_click, Some(&elsewhere), now),
        "an item in another folder is not the file the click was on, whatever box it is drawn in"
    );

    // No place answered: an impossible comparison is never made in the click's favour.
    assert!(
        !watch.click_picked_item(under_the_click, None, now),
        "a place nobody answered is not the place the click was made in"
    );

    // Item box does not hold the click point: the shell's own move.
    assert!(
        !watch.click_picked_item((0, 0, 60, 40), Some(&clicked_in), now),
        "the item has to be drawn where the click landed"
    );

    // Hold expired (`PIN_CLICK_RETRY_MS` exceeded): no longer a click whatever the focus does.
    let mut expired = watch;
    if let Some(held) = expired.pending.as_mut() {
        held.at = now - Duration::from_millis(PIN_CLICK_RETRY_MS + 1);
    }
    assert!(
        !expired.click_picked_item(under_the_click, Some(&clicked_in), now),
        "a focus that moves after the hold is over is nobody's pick"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::note_selection`: with
/// `clicked`, any `Some(path)` is offered (even in a new listing) and updates `sel_selected`; a
/// `None` keeps the old `sel_selected`. Without `clicked`: first sighting, changed place, or first
/// non-`None` after a miss baselines and returns `None`; a `None` is a miss and keeps the baseline;
/// a different `Some(path)` is the pick; the same file is `None`.
///
/// "Selection the listing holds" is the view's selection pattern (`selected_file_in_view`), whoever
/// has the keyboard.
#[test]
fn a_selection_change_in_the_watched_listing_is_a_pick() {
    let watched = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let elsewhere = HoverLocation {
        location_url: Some("file:///D:/Pictures/2024".to_string()),
        ..watched.clone()
    };
    let one = std::path::PathBuf::from("D:/Pictures/one.png");
    let two = std::path::PathBuf::from("D:/Pictures/two.png");
    let three = std::path::PathBuf::from("D:/Pictures/2024/three.png");

    let mut watch = PinUpdateWatch::default();

    // First sighting baselines: the listing's initial selection is not a pick.
    assert_eq!(
        watch.note_selection(watched.clone(), Some(one.clone()), false),
        None,
        "the first sighting baselines rather than offers"
    );
    assert_eq!(watch.sel_selected.as_deref(), Some(one.as_path()));

    // Another file in the same listing is the pick (click or key not asked).
    assert_eq!(
        watch.note_selection(watched.clone(), Some(two.clone()), false),
        Some(two.clone()),
        "a change in the watched listing is a pick"
    );

    // No change is nothing, however often it is seen.
    assert_eq!(
        watch.note_selection(watched.clone(), Some(two.clone()), false),
        None,
        "seeing the same selection again is not another pick"
    );

    // Fresh listing baselines rather than offering what it holds: no following a folder change.
    assert_eq!(
        watch.note_selection(elsewhere.clone(), Some(three.clone()), false),
        None,
        "a folder moved to is a fresh baseline, not a pick"
    );
    assert_eq!(watch.sel_selected.as_deref(), Some(three.as_path()));

    // Exception: with a click in hand (`clicked`), the click's selection is offered even in a
    // listing the watch has not seen (the click selects before the shell reports it).
    let mut fresh = PinUpdateWatch::default();
    assert_eq!(
        fresh.note_selection(elsewhere.clone(), Some(three.clone()), true),
        Some(three.clone()),
        "a click's selection is that click's pick even in a new listing"
    );

    // A click the shell has not caught up with (`None`) offers nothing and keeps the old baseline,
    // so the later change offers.
    let mut lagging = PinUpdateWatch::default();
    assert_eq!(
        lagging.note_selection(watched.clone(), Some(one.clone()), false),
        None
    );
    assert_eq!(
        lagging.note_selection(watched.clone(), None, true),
        None,
        "a click nothing is reported for yet offers nothing"
    );
    assert_eq!(
        lagging.sel_selected.as_deref(),
        Some(one.as_path()),
        "and the old answer is left standing for the change"
    );
    assert_eq!(
        lagging.note_selection(watched.clone(), Some(two.clone()), false),
        Some(two.clone()),
        "which the change then offers"
    );
}

/// CONTRACT: `PinUpdateWatch::note_selection` treats `selected: None` in the watched listing as a
/// miss: it returns `None` and keeps `sel_selected` standing, so recovering the same file is not
/// offered.
///
/// WHY: a transient `None` (gap under the pointer, UIA miss while the mouse moves — e.g. while the
/// pin's own Previous/Next walk moves the selection) cleared the baseline and made the return to
/// the same file read as a change.
#[test]
fn a_selection_miss_in_the_watched_listing_is_not_a_pick() {
    let watched = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let one = std::path::PathBuf::from("D:/Pictures/one.png");
    let two = std::path::PathBuf::from("D:/Pictures/two.png");

    let mut watch = PinUpdateWatch::default();
    assert_eq!(
        watch.note_selection(watched.clone(), Some(one.clone()), false),
        None
    );

    assert_eq!(
        watch.note_selection(watched.clone(), None, false),
        None,
        "a miss names no file and offers none"
    );
    assert_eq!(
        watch.sel_selected.as_deref(),
        Some(one.as_path()),
        "and the baseline is left standing"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(one.clone()), false),
        None,
        "so recovering the same file is not a pick"
    );

    assert_eq!(
        watch.note_selection(watched.clone(), Some(two.clone()), false),
        Some(two.clone()),
        "while a genuinely different file still is"
    );

    // A first sighting that is `None` baselines `sel_selected = None`, so the first file seen
    // baselines rather than offering.
    let mut missed = PinUpdateWatch::default();
    assert_eq!(missed.note_selection(watched.clone(), None, false), None);
    assert_eq!(
        missed.note_selection(watched.clone(), Some(one.clone()), false),
        None,
        "the first file actually seen is the baseline, not a pick"
    );
    assert_eq!(
        missed.note_selection(watched.clone(), Some(one.clone()), false),
        None
    );
}

/// CONTRACT: `src/shell/explorer_hook/window_state.rs::a_rest_is_a_hover(on_hover, arrived,
/// spent, settled)` is `on_hover && arrived && !spent && settled`.
///
/// WHY `spent`: a press on a row of this app's own pin/bubble menu is answered by that row (the
/// hand does not move; the panel vanishes and the listing is under it). Read as a hover, that rest
/// would offer the file the row covered — nobody's pick — and an update naming the file the pin
/// still shows brings a pin put away by that press back (`bring_a_put_away_pin_back`,
/// `src/ui/preview_window/pin_lifecycle.rs`). `spent` holds until the hand moves (new rest).
/// Explorer's own popups are not spent: they are the listing being worked in.
/// NOTE: asserted on the rule; the tick needs a real pointer/shell and only feeds it.
#[test]
fn a_rest_a_menu_already_answered_is_not_a_hover() {
    assert!(
        a_rest_is_a_hover(true, true, false, true),
        "a hand that has arrived and been still for the delay is hovering the file under it"
    );
    assert!(
        !a_rest_is_a_hover(true, true, true, true),
        "and a rest the press on a row already answered is not a hover, however long it is held"
    );
    assert!(
        !a_rest_is_a_hover(false, true, false, true),
        "a setting that asks for no hovers is asking for none"
    );
    assert!(
        !a_rest_is_a_hover(true, false, false, true),
        "and a hand that has not moved at all since the pin went up has not come to rest on a file"
    );
    assert!(
        !a_rest_is_a_hover(true, true, false, false),
        "nor has one that has not been still for the delay a preview is given"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::listing_item_focused` is
/// `focused_listing_item && !press_on_no_item` — the hook's published `PIN_LISTING_ITEM_FOCUSED`
/// for `Pin Mode → Shortcuts → In-Focus Only`.
///
/// `focused_listing_item` is the focus probe's item-in-file-view; `press_on_no_item` is set by any
/// raw press and cleared only by a UIA item at the press point, a focus-probe read that sees an
/// item in the file view (or a changed focused item), or `!explorer_foreground` (covers listing
/// chrome, empty view, another program, this app's own windows). A swap (`note_shown`) keeps both
/// facts.
#[test]
fn a_press_on_no_item_hides_the_listings_focus_until_an_item_is_focused() {
    let mut watch = PinUpdateWatch::default();
    assert!(!watch.listing_item_focused());

    watch.focused_listing_item = true;
    assert!(
        watch.listing_item_focused(),
        "a probe that saw an item focused is in focus while no press landed elsewhere"
    );

    watch.press_on_no_item = true;
    assert!(
        !watch.listing_item_focused(),
        "a press on the toolbar, navigation pane, address or search bar, title bar or an empty view is no item"
    );

    watch.showing = Some(PathBuf::from("one.png"));
    watch.note_shown(Path::new("two.png"));
    assert!(
        !watch.listing_item_focused(),
        "a swap keeps a press's suppression"
    );

    watch.press_on_no_item = false;
    assert!(
        watch.listing_item_focused(),
        "and a swap keeps the focused item the probe saw"
    );
}

/// CONTRACT: `src/shell/explorer_hook/pin_watch.rs::PinUpdateWatch::selection_witness` reads no
/// selection and offers nothing on a wheel advance with no click/key/selection-event witness: the
/// first tick baselines all tickets, and a later wheel advance with no due witness sets
/// `sel_needs_rebaseline` and returns `None`.
///
/// WHY: a pure scroll raises no listing selection event (`is_a_listing_selection_event` excludes
/// `EVENT_OBJECT_SELECTIONWITHIN`), so its ticket stays put and the wheel cannot make the pin read
/// the row under a parked pointer.
#[test]
fn a_scroll_with_no_click_key_or_selection_event_witness_reads_no_selection() {
    let mut watch = PinUpdateWatch::default();

    assert_eq!(
        watch.selection_witness(false, 5, 10, 20),
        None,
        "the first tick of a watch is a baseline for all the witnesses"
    );
    assert!(
        !watch.sel_needs_rebaseline,
        "and reads nothing to re-baseline yet"
    );
    assert_eq!(
        watch.selection_witness(false, 5, 10, 21),
        None,
        "a wheel that advanced with no click, key or selection event is no witness to read the selection"
    );
    assert!(
        watch.sel_needs_rebaseline,
        "and marks the baseline so the next real click or key re-baselines it"
    );
}

/// CONTRACT: after a wheel advance sets `sel_needs_rebaseline`, the next due witness clears
/// `sel_place`/`sel_selected` and the flag before returning the witness, so the following
/// `note_selection` read baselines instead of offering a change against a pre-scroll listing
/// (`PinUpdateWatch::selection_witness`).
#[test]
fn a_wheel_advanced_rebaseline_prevents_a_stale_offer() {
    let watched = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let one = std::path::PathBuf::from("D:/Pictures/one.png");
    let two = std::path::PathBuf::from("D:/Pictures/two.png");
    let mut watch = PinUpdateWatch {
        sel_place: Some(watched.clone()),
        sel_selected: Some(one.clone()),
        ..PinUpdateWatch::default()
    };

    assert_eq!(watch.selection_witness(false, 1, 0, 1), None);
    assert_eq!(watch.selection_witness(false, 1, 0, 2), None);
    assert!(watch.sel_needs_rebaseline);

    assert_eq!(
        watch.selection_witness(false, 2, 0, 2),
        Some(SelectionWitness::Keyboard),
        "a key that walked the listing is a real witness after the scroll"
    );
    assert!(
        watch.sel_place.is_none() && watch.sel_selected.is_none(),
        "and the stale baseline is dropped so the read starts clean"
    );
    assert!(
        !watch.sel_needs_rebaseline,
        "and the flag is spent by the witness"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(two.clone()), false),
        None,
        "the re-baselining read takes the new selection as its baseline rather than offering it"
    );
    assert_eq!(watch.sel_selected.as_deref(), Some(two.as_path()));
}

/// CONTRACT: `PinUpdateWatch::selection_witness` returns `SelectionWitness::Keyboard` when the
/// keyboard ticket advanced with no wheel between; `note_selection` then offers the changed
/// selection (`src/shell/explorer_hook/pin_watch.rs`).
#[test]
fn a_keyboard_witness_without_a_wheel_offers_the_selection_change() {
    let watched = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let one = std::path::PathBuf::from("D:/Pictures/one.png");
    let two = std::path::PathBuf::from("D:/Pictures/two.png");
    let mut watch = PinUpdateWatch::default();

    assert_eq!(watch.selection_witness(false, 7, 0, 30), None);
    assert_eq!(
        watch.selection_witness(false, 8, 0, 30),
        Some(SelectionWitness::Keyboard),
        "the keyboard ticket advanced with no wheel in between"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(one.clone()), false),
        None,
        "the first sighting baselines"
    );
    assert_eq!(
        watch.selection_witness(false, 9, 0, 30),
        Some(SelectionWitness::Keyboard),
        "the next key that walked the listing is another witness"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(two.clone()), false),
        Some(two.clone()),
        "and the selection change it made is offered"
    );
}

/// CONTRACT: a click (`clicked` true) is a `SelectionWitness::Click` with no keyboard walk; the
/// click selects the file before the shell reports it, so `note_selection(..., clicked: true)`
/// offers the reported selection. After a wheel advance, the click witness still clears the stale
/// baseline and offers its selection.
#[test]
fn a_click_event_witness_offers_the_clicked_selection() {
    let watched = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let one = std::path::PathBuf::from("D:/Pictures/one.png");
    let two = std::path::PathBuf::from("D:/Pictures/two.png");
    let three = std::path::PathBuf::from("D:/Pictures/three.png");
    let mut watch = PinUpdateWatch::default();

    assert_eq!(watch.selection_witness(false, 3, 0, 9), None);
    assert_eq!(
        watch.note_selection(watched.clone(), Some(one.clone()), false),
        None,
        "the baseline read before any click is not a pick"
    );
    assert_eq!(
        watch.selection_witness(true, 3, 0, 9),
        Some(SelectionWitness::Click),
        "a click is a witness even when no key walked and no wheel turned"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(two.clone()), true),
        Some(two.clone()),
        "and the clicked selection is offered"
    );

    // Click after a scroll: the rebaseline drops the stale place/selection, and a click's
    // `Some(path)` is offered whatever the baseline was.
    assert_eq!(watch.selection_witness(false, 3, 0, 10), None);
    assert!(watch.sel_needs_rebaseline);
    assert_eq!(
        watch.selection_witness(true, 3, 0, 10),
        Some(SelectionWitness::Click),
        "the click is a witness after the scroll"
    );
    assert!(
        watch.sel_place.is_none() && watch.sel_selected.is_none(),
        "and the stale baseline was dropped before the click's read"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(three.clone()), true),
        Some(three.clone()),
        "and its selection is offered even though the baseline was just dropped"
    );
}

/// CONTRACT: `SelectionWitness::SelectionEvent` is due when `sel_event_ticket` advanced against
/// `seam::selection_event_ticket` (bumped by
/// `src/shell/explorer_hook/selection_events.rs::listing_selection_changed`), independent of a
/// keyboard ticket just spent.
///
/// WHY: a held arrow bumps the keyboard ticket on key-down before Explorer applies it; that tick
/// reads the old selection and spends the key witness. The selection event raised when Explorer
/// applies the key then offers the landed file instead of losing it.
#[test]
fn a_selection_event_after_a_premature_keyboard_read_offers_the_landed_file() {
    let watched = HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some("file:///D:/Pictures".to_string()),
        view_hwnd: Some(0x1234),
    };
    let file6 = std::path::PathBuf::from("D:/Pictures/file 6.png");
    let file7 = std::path::PathBuf::from("D:/Pictures/file 7.png");
    let mut watch = PinUpdateWatch::default();

    assert_eq!(
        watch.selection_witness(false, 5, 10, 20),
        None,
        "the first tick baselines the keyboard, selection-event and wheel tickets"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(file6.clone()), false),
        None,
        "the first sighting baselines on file 6"
    );

    assert_eq!(
        watch.selection_witness(false, 6, 10, 20),
        Some(SelectionWitness::Keyboard),
        "the held arrow's key-down bumps the keyboard ticket"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(file6.clone()), false),
        None,
        "but Explorer has not applied it yet: the tick reads file 6 and spends the key's ticket"
    );

    assert_eq!(
        watch.selection_witness(false, 6, 11, 20),
        Some(SelectionWitness::SelectionEvent),
        "the listing's selection event after applying the key is a witness of its own"
    );
    assert_eq!(
        watch.note_selection(watched.clone(), Some(file7.clone()), false),
        Some(file7.clone()),
        "so the landed file 7 is read and offered"
    );
}

/// CONTRACT: `PinUpdateWatch::selection_witness_due` is side-effect-free; a due keyboard/selection-
/// event witness is spent only by `selection_witness`, after `follow_selection`'s gates (pointer
/// over Explorer, `click_place` answered), so a tick that returns early leaves it due next tick.
#[test]
fn an_early_return_before_reading_keeps_a_selection_event_witness_pending() {
    let mut watch = PinUpdateWatch::default();

    assert_eq!(
        watch.selection_witness(false, 5, 10, 20),
        None,
        "the first tick baselines the tickets"
    );
    assert_eq!(
        watch.selection_witness_due(false, 5, 11),
        Some(SelectionWitness::SelectionEvent),
        "a listing selection event is due"
    );
    assert_eq!(
        watch.selection_witness_due(false, 5, 11),
        Some(SelectionWitness::SelectionEvent),
        "an early return before the read leaves the witness unspent and still due"
    );

    assert_eq!(
        watch.selection_witness(false, 5, 11, 20),
        Some(SelectionWitness::SelectionEvent),
        "the tick that makes the read spends the witness"
    );
    assert_eq!(
        watch.selection_witness_due(false, 5, 11),
        None,
        "so the same event is not read a second time"
    );
}

/// CONTRACT: `src/shell/explorer_hook/selection_events.rs::is_a_listing_selection_event(event,
/// class_name)` is true iff `event` is in `EVENT_OBJECT_FOCUS..=EVENT_OBJECT_SELECTIONREMOVE` and
/// `class_name` exactly matches (ASCII case-insensitive, no substring) `DirectUIHWND`,
/// `SysListView32` or `SHELLDLL_DefView`.
///
/// WHY: `EVENT_OBJECT_SELECTIONWITHIN` (0x8009) is outside the range on purpose — it fires while a
/// list scrolls without a different item picked, and a wheel is no witness
/// (`PinUpdateWatch::selection_witness`). Explorer chrome (`ToolbarWindow32`, `Edit`, address band,
/// tree) matches no item host, so a focus move there wakes nothing.
#[test]
fn a_listing_selection_event_is_read_only_from_an_item_host_and_not_from_chrome() {
    use windows::Win32::UI::WindowsAndMessaging::{
        EVENT_OBJECT_FOCUS, EVENT_OBJECT_LOCATIONCHANGE, EVENT_OBJECT_SELECTION,
        EVENT_OBJECT_SELECTIONADD, EVENT_OBJECT_SELECTIONREMOVE, EVENT_OBJECT_SELECTIONWITHIN,
    };

    let utf16 = |name: &str| -> Vec<u16> {
        std::ffi::OsStr::new(name)
            .encode_wide()
            .collect::<Vec<u16>>()
    };
    let hosts = [
        utf16("DirectUIHWND"),
        utf16("SysListView32"),
        utf16("SHELLDLL_DefView"),
    ];

    for event in [
        EVENT_OBJECT_FOCUS,
        EVENT_OBJECT_SELECTION,
        EVENT_OBJECT_SELECTIONADD,
        EVENT_OBJECT_SELECTIONREMOVE,
    ] {
        for host in &hosts {
            assert!(
                is_a_listing_selection_event(event, host),
                "an item host's selection or focus event is read"
            );
        }
    }

    assert!(
        !is_a_listing_selection_event(EVENT_OBJECT_SELECTIONWITHIN, &hosts[0]),
        "selection within a control is no witness, so pure scrolling cannot drive a read"
    );
    assert!(
        !is_a_listing_selection_event(EVENT_OBJECT_SELECTIONWITHIN, &hosts[1]),
        "nor is it for a plain list view"
    );
    assert!(
        !is_a_listing_selection_event(EVENT_OBJECT_LOCATIONCHANGE, &hosts[0]),
        "an event outside the selection range is not read"
    );

    for chrome in [
        "ToolbarWindow32",
        "Edit",
        "Breadcrumb Parent",
        "Address Band Root",
        "CabinetWClass",
        "SysTreeView32",
    ] {
        assert!(
            !is_a_listing_selection_event(EVENT_OBJECT_FOCUS, &utf16(chrome)),
            "{chrome} is chrome, not an item host"
        );
    }
}
