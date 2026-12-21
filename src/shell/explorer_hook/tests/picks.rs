use super::*;

/// A negative answer kept against an item outlives the tick that read it, and that is
/// what the click retry has to drop before it asks again.
///
/// A look that finds an item and cannot name a file for it is kept as an answer, because most
/// of the time that is what it is — a folder, an application, a name no kind claims. Nothing
/// tells that apart from a click read before the shell caught up with the focus move, so a
/// retry that kept the memo would be answered with the negative it was sent to replace (see
/// the retry in `PinUpdateWatch::follow`).
#[test]
fn a_negative_item_answer_outlives_the_tick_that_read_it() {
    // `ItemResolver::default()` rather than `ItemResolver::new`, which asks the shell for a
    // window collection this test has no apartment to ask it with.
    let mut resolver = ItemResolver::default();
    let point = POINT { x: 40, y: 60 };
    let bounds = (10, 50, 400, 70);

    // The shape both a folder and a listing caught mid-move produce: an item, and no
    // file to be had for it.
    resolver.remember_probe(point, None);
    resolver.remember_item(&PointerLook {
        path: None,
        item_bounds: Some(bounds),
        drawn_in: 0,
    });

    // The pointer's own answer belongs to the tick that produced it, so the next tick
    // begins with neither the point memo nor — which is the point of this test — the
    // item's.
    resolver.forget_probe();
    assert!(
        resolver.probed_at(point).is_none(),
        "the tick's own answer does not outlive the tick"
    );
    assert!(
        matches!(resolver.item_under(point, 0), Some(None)),
        "but the item's negative answer does, and it is the one a retry would read"
    );

    // Which is why the retry drops it rather than asking the item again: this is what
    // makes the ask a real one, so a shell that has caught up with the focus by now is
    // free to answer differently than it could not a moment ago.
    resolver.forget_item();
    assert!(
        resolver.item_under(point, 0).is_none(),
        "so the retry reads the shell instead of the answer it is replacing"
    );

    // The same memo holds a positive answer, and a wheel scroll under a parked pointer is what
    // makes it stale: the view's screen box does not move, so the row read at the point before
    // the scroll would still answer as inside that box after it.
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

    // A scroll moves another row under the pointer: dropping the item makes the answer a fresh
    // question rather than one replayed for the row that was there before it.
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

/// A click on a pinned window is a click on the listing the window is standing over: the
/// reading that asks what file is at the point, rather than what is on top of it, is the
/// one the pick was always asking. A click over neither is still refused.
#[test]
fn a_click_on_a_pinned_window_is_a_click_on_the_listing_under_it() {
    // The reported case: the pointer is on this app's own window, which is standing on a
    // listing. Explorer is not under the pointer at all, by `WindowFromPoint`'s answer.
    assert!(
        click_is_over_a_listing(false, true),
        "a click on a pinned window over a listing is a click on that listing"
    );

    // The ordinary case, unchanged.
    assert!(
        click_is_over_a_listing(true, false),
        "a click on Explorer's own window is a click on a listing"
    );
    assert!(
        click_is_over_a_listing(true, true),
        "and both at once is still one"
    );

    // And the case that must stay refused: nothing under the pointer is a listing.
    assert!(
        !click_is_over_a_listing(false, false),
        "a click on the desktop, or another program, has no listing behind it to read"
    );
}

/// A press whose point is inside the pin's own box is a press on the pin, whatever the hit test
/// under it names.
///
/// The reported fault: a maximized pin's double-clicked content lowered it behind Explorer. A film's
/// host answers `HTTRANSPARENT`, so `WindowFromPoint` over the pin names the Explorer frame the pin
/// was fitted over; read as that frame's, the press holds the gap between the rows, picks no file,
/// and the pin is put back behind the listing for it. The box is what refuses that answer, and it
/// refuses it whether or not a file is under the point: a press on the pin is not the listing's.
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

    // The box is the pin's own reading and not the point's: a press outside it is the listing's
    // whatever else is true, and a watch with no box in hand — the first tick of one — has none.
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

    // The reading a window gives the right and bottom edges: outside the box, as every other box
    // this hook holds is read (see `point_in_box`).
    assert!(
        !press_is_on_the_pin(true, POINT { x: 400, y: 150 }, Some(pin_box)),
        "the box's own right edge is outside it"
    );
}

/// A press read on the tick this app's own window moved under a hand that did not move is neither a
/// pick nor a no-pick: nothing is lowered.
///
/// The reported fault: the pin's own gesture — a resize, a maximize, a double-clicked picture — moved
/// the window out from under the hand, and the press of the same gesture was read against whatever
/// the move had uncovered. Explorer's frame is what the hit test names there, the point holds no file,
/// and the press was answered as a no-pick: the pin lowered itself behind the listing it had just
/// moved over. The point is outside the pin's new box, which is why the box alone cannot refuse it
/// (see `press_is_on_the_pin`).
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

    // The hand has not moved, so the point is still the one it was on — and the pin is no longer
    // there. Explorer's frame is what reads under it.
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

    // A pin that stood still, and a tick that read no press, are not this gesture.
    assert!(
        !press_is_the_pins_own_gesture(true, false),
        "a press read on a tick the pin did not move is the listing's own"
    );
    assert!(
        !press_is_the_pins_own_gesture(false, true),
        "and a tick that read no press names no gesture of the pin's"
    );
}

/// A press on the pin's own caption buttons is the pin's, not the listing the pin stands over.
///
/// The reported fault: the hand is on a file in Explorer, the pin stands over it, and the user
/// clicks the pin's Minimize. The press lands on this app's own window, which the hook reads as a
/// press on the listing underneath — so the file drawn under the chrome was being offered to the
/// pin on the same click that minimized it. The button's own geometry is what tells them apart,
/// and nothing below the caption strip loses the pass-through a click on a pinned window has.
#[test]
fn a_press_on_the_pins_caption_button_is_not_a_pick_of_the_file_under_it() {
    // The hook's reading of the press: the window under it is the pin's, standing over a listing,
    // and the point is on a pin button (`pin_button_covers` answered that).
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

    // The media below the strip keeps the pass-through: a click on a pinned window is a click on
    // the listing underneath, and only the caption's buttons are the pin's (see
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

    // A tick that read no press names no chrome, however the point sits.
    assert!(
        !press_is_the_pins_chrome(false, on_a_pin_button),
        "a tick with no press spends nothing"
    );
}

/// A press aimed at a menu popup is not a press on the listing that popup was covering:
/// `View ▸ Tiles` and `Sort ▸ Name` sit over rows, and the press that picks one dismisses
/// it without the hand moving. Which tick reads the press is the shell's choice and not the
/// rule's — it is up on one, down on the next, or down already on both — so all three are
/// refused. A press over a listing that was never a menu under it is unchanged.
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

    // The popup is read on the tick the press bit is spent on, and a XAML popup hides rather
    // than going away: `IsWindow` answers for it all the way through.
    assert!(
        !press_is_a_listing(true, false, false, true, false),
        "a press read while the popup is still up is a press on the popup"
    );

    // The toolbar button that opened it is chrome by the same rule and reads the same way.
    assert!(
        !press_is_a_listing(true, false, false, true, true),
        "and so is the press that opened it"
    );

    // The poll after it closed: the window under the point is the listing again, which is
    // why only the tick before can tell this press from a click on that row.
    assert!(
        !press_is_a_listing(true, false, false, false, true),
        "a press whose previous window was the popup is that popup's, not the row behind it"
    );
    assert!(
        !press_is_a_listing(false, true, false, false, true),
        "and it is refused over a pinned window as well"
    );

    // A hand that came from the desktop or from the pin itself is not a hand that just
    // dismissed a menu, however few ticks apart the two ticks are.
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

/// Every press in Explorer's own window is answered, whatever it named: the listing is answered for
/// a press that picked no file as much as for one that did — a press on the path bar, a tab, the
/// toolbar or a menu over the rows says the user is working in the listing, and the pin goes behind
/// it. What is *not* answered is a press on this app's own window, which is the pin being used, a
/// press in another program, which names no listing to answer for, and a press that destroyed the
/// window it landed on, which names no place to go behind.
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

/// A press that lands anywhere but the pin's own window is a press the pin window never
/// sees: it is `WS_EX_NOACTIVATE` and holds no capture, so nothing its procedure is sent can
/// answer for a hand on another app's window, the tray, or the pin's own bubble. The Explorer
/// hook polls every press and is the only side that can, so it publishes these — and only
/// these — to close the card's menu where one is up. A press on the pin's own window is that
/// window's own to answer (see `pinned_menu_press`), and is not published.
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

/// The dismissal verdict answers from the tick's one reading of the pointer —
/// the one the tick opened with — and from nothing else: the press the tick's
/// input pass read is judged against the window that reading named, and never
/// against a window a reading made later in the tick would name. The first
/// press on a window is the press that activates it, and the two readings of
/// one tick can name different windows, so the verdict is asked of the tick's
/// own reading alone. A reading that named no window at all is not the pin's
/// own either, so a press under it is still published; a tick with no press
/// publishes nothing, whichever window its reading named.
///
/// The one case this cannot put on a screen is the reading that names the
/// pin's own window — that identity belongs to a window on somebody's screen,
/// which is a rule that goes untested (see
/// `a_press_on_another_window_is_published_but_one_on_the_pin_is_not` for the
/// rule itself, with the window's identity handed in).
#[test]
fn the_dismissal_verdict_answers_from_the_ticks_opening_pointer_read() {
    let foreign = PointerTick {
        point: POINT { x: 12, y: 34 },
        dpi: 96,
        // Some other app's window. No test has the preview window up, so the
        // identity check answers false for any handle a test can name.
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

/// The bubble's handle put where a test asks, and put back when the guard is dropped.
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

/// A press on the bubble is not published either: a collapsed pin leaves no window on
/// screen but the bubble, the bubble carries the same menu a card does, and a press on it
/// is answered there rather than out here (see `bubble_menu_press`). The bubble's handle
/// is a slot rather than a window on somebody's screen, so this is the one identity of
/// the pin's own a test can put in the reading.
///
/// **And the bubble's menu is one of the pin's own panels for the hook's chrome rule too.** The menu
/// has no window of its own: the bubble grows down to hold it, so a press on a row lands on the
/// bubble while the panel is up, and on the listing the panel covered on the tick after the row was
/// pressed. Both ticks have to read as the menu's press, or that press becomes a click on the file
/// behind it (see `window_is_menu_popup_chrome` and `press_is_on_the_pins_own_menu`).
#[test]
fn a_press_on_the_bubble_is_the_pins_own_and_is_not_published() {
    // Whatever the slot held before this test asked is put back when the test is done,
    // even by a failure: a handle left in it is a handle every test after it reads (see
    // `BubbleHwndPutBack`).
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

/// The pin menu's handle put where a test asks, and put back when the guard is dropped.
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

/// A press on the pin menu itself is not published: when opened near the bottom or right
/// screen edge, the popup clamps upward and can sit directly under the cursor. The press
/// on it is answered by the menu's own window procedure rather than dismissed by the
/// Explorer hook (see `pin_menu_window_is_at` and `pin_menu_dismiss_ask`).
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

/// A pointer that has left the item the preview on screen is about has moved,
/// whether or not it went far enough to clear the threshold: the threshold is a
/// hand's own jitter, and a row of the list crossed under it would otherwise
/// leave the preview of the file that was left behind on screen, with the probe
/// that would have noticed held behind a single probe per parked cursor. The two
/// states that are not a move are the ones where there is nothing on screen to
/// leave, and the pointer a preview is holding — see
/// `pointer_moved_off_the_hovered_item`.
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

/// A look that answered nothing is not a verdict on its own: the item it found says
/// which of the two things it was. The same item — the box the preview was resolved
/// from, still under the pointer — is a read that failed, and the preview of that file
/// is owed the question asked again rather than being taken down and put back. Another
/// item's box is a pointer that has moved onto something with no preview of its own —
/// an application, a folder — where the look answered properly and the preview of the
/// file that was left has to go with it. A hover with no box of its own holds nothing
/// back, and a box that no longer holds the pointer is not a box it is still on.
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

/// The item the keyboard has landed on counts only where it landed in the place the pin's watch
/// was already watching: another folder, another tab of one window and another window all move
/// the focus without a key having moved it, and read as a pick they are a pin following the
/// user's navigation — see `PinUpdateWatch::note_place`.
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

/// The item the focus lands on is a file the user picked only where a key that walks a listing
/// is what moved it there: an Enter, a Delete, a click, a shortcut and any key held with a
/// modifier down all put the focus somewhere without a key walking it there, and the place
/// cannot be asked for an answer where the shell describes one — see
/// `PinUpdateWatch::focus_moved_by_key`.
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

    // A key held down says so on every tick, which is what a listing walked with a held arrow
    // is: the witness is taken again for as long as the walk lasts.
    watch.note_focus_move(walking, started + Duration::from_millis(1000));
    watch.note_focus_move(walking, started + Duration::from_millis(1030));
    assert!(watch.focus_moved_by_key(started + Duration::from_millis(1040)));

    // And a move that is not a walk takes it away — an arrow pressed before an Enter, which is
    // how a folder is opened from the keyboard, does not stand as the witness for the item that
    // Enter lands the focus on, and neither does a key that is part of a chord.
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

/// The first selection a user makes after a folder change is a pick, even though the watch
/// could not read where the folder change landed it.
///
/// A view cannot be described while it is navigating, so the landing on a new folder's first
/// item — the item Explorer focuses on its own when a folder opens — is read with no place at
/// all. The place the watch held describes the folder that has just been left, so keeping it
/// made the *first* read that succeeded the user's own key press, compared against the folder
/// before it and read as a move: one selection swallowed per folder change, and every one after
/// it answered, which is what was reported — "selecting the second file updates it".
#[test]
fn the_first_selection_after_a_folder_change_is_a_pick() {
    let here = |url: &str| HoverLocation {
        folder: None,
        search_root: None,
        location_url: Some(url.to_string()),
        view_hwnd: Some(0x1234),
    };
    let started = Instant::now();

    // The watch is settled on a listing: an item the keyboard is on, in a place of its own.
    let mut watch = PinUpdateWatch {
        focused: Some(FocusedItemKey {
            name: "notes.txt".to_string(),
            rect: (0, 100, 200, 120),
        }),
        ..PinUpdateWatch::default()
    };
    watch.note_place(Some(here("file:///D:/Notes")));

    // The folder is opened with a double-click. The focus lands on its first item, and the place
    // that item is read in cannot be answered — a view mid-navigation describes nothing.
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

    // The user's first arrow key. The place answers now, for the first time since the listing
    // was replaced — and it is the pick, not the folder change, that this read belongs to.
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

    // And the place is the one in hand from here, so the second key is measured against the
    // listing it is walking rather than against the folder before it.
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

    // What the place rule is for is untouched: a listing that changed under a key walk is a
    // move, not a pick, and nothing is offered out of it.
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

    // And a move nothing was asked for still offers nothing at all — with or without a place in
    // hand, which is what the witness alone has always decided.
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

/// A click re-armed on the file the pin already shows keeps the listing it was made in, and
/// only its clock moves.
///
/// The press bit is spent the moment the button goes down, so the tick that sees the click
/// is a tick *after* it, and the view under the pointer by then is the answer to the retry
/// rather than a fresh place. Reading the place again would compare the retry against the
/// listing that click itself produced — which never differs — and the click would never be
/// released (see `PinUpdateWatch::answer_click`).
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

    // The second click is on the file the pin is already showing, which is the case that
    // re-arms rather than releases. Its clock is named rather than read from the machine, because
    // the two `Instant::now()`s of a test are as likely as not to be the same instant: the clock a
    // retry is armed by has a granularity, and a test that read it twice would be asserting that a
    // tick went by between two reads of it.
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

/// A pin shown another file is not a watch beginning: the item the keyboard is on, the place it
/// was read in and the hand having arrived are the listing's and the hand's, and a swap that
/// forgot them made the first selection a user makes after pressing the pin and clicking back
/// into Explorer a baseline rather than a pick — see `PinUpdateWatch::note_shown`.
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

    // A pin taken up begins from nothing: what is on the keyboard when it comes up is a
    // baseline, not a choice.
    watch.note_shown(Path::new("D:/Pictures/one.png"));
    assert!(
        watch.focused.is_none() && watch.place.is_none() && !watch.arrived,
        "a watch that has not watched anything holds no baseline to keep"
    );

    // A listing is read into it, and the hand arrives. A click is held for a retry, as one
    // that landed while the shell was still catching up would be, and the key that walked the
    // listing and the selection event the listing reported are both the listing's own.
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

    // A swap throws the pointer's own reading away and nothing else.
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

    // And so the first item the focus lands on after the swap is a change the watch already
    // had a baseline for — which is what makes it a pick rather than a baseline. `FocusedItemKey`
    // is compared by its name and its box rather than as a whole, which is the same pair the
    // watch itself tells one observation from the next by.
    assert_ne!(
        watch.focused.as_ref().map(|key| (&key.name, key.rect)),
        Some((&"two.png".to_string(), (0, 120, 200, 140))),
        "the first selection after the swap is a different item from the one before it"
    );
}

/// A pin taken up again — a new pin, after the old one was closed — is a watch that has watched
/// nothing, and begins from nothing whatever the listing had on the keyboard.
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

    // A pin is up again on another file, after the first was taken down: the watch was reset
    // while nothing was pinned (see `PinUpdateWatch::follow`), so this is a take-up.
    watch = PinUpdateWatch::default();
    // A click is left held across a pin that is over, and a pin taken up afterwards is the
    // watch beginning: the click was measured against a window that is not there now.
    watch.pending = Some(PendingClick {
        at: Instant::now(),
        point: POINT { x: 40, y: 60 },
        place: None,
    });
    // The selection the listing held goes with it, for the same reason: it was read in a
    // listing this pin is not standing over.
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

/// A pin that has moved its own window under a hand that has not moved is not the window this
/// watch's readings were taken against: the click it is holding for a retry, the settle and the
/// probe were all measured against where the window was, and the file under the point now is
/// whatever the move uncovered — a file the hand never chose (see
/// `PinUpdateWatch::note_pin_box`).
#[test]
fn a_pin_that_moves_under_the_hand_gives_up_the_click_it_is_holding() {
    let stood = (100, 120, 500, 400);
    let moved = (600, 300, 900, 500);
    let mut watch = PinUpdateWatch::default();

    // The first reading of the pin's own window is a baseline, like the first item the keyboard is
    // on: a pin taken up is a window this watch has not seen before, and there is nothing it has
    // moved from.
    assert!(
        !watch.note_pin_box(Some(stood)),
        "the first sighting of the pin's window is not a move"
    );
    assert!(
        !watch.note_pin_box(Some(stood)),
        "and a window that stands still has not moved"
    );

    // A click is held for a retry, as one that landed while the shell was still catching up is,
    // and the hand has come to rest on it.
    watch.pending = Some(PendingClick {
        at: Instant::now(),
        point: POINT { x: 120, y: 140 },
        place: None,
    });
    watch.arrived = true;
    watch.probed = true;
    watch.settled_at = Some(Instant::now());
    watch.press_point = Some((POINT { x: 120, y: 140 }, Instant::now()));

    // The double-click puts the window back in the middle of its screen while the hand stays where
    // it was, which is the move the shell must not answer a click through.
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

/// The rule the two places a click is answered by ask, with the window's box handed in: a box that
/// has changed is a window that has moved, and a box that could not be read is a reading of its own
/// rather than no answer at all — what this app's window does between two ticks while a pin is up
/// is stand (see `the_pin_window_moved`).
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

/// The second press of the double-click that opened a folder is not a pick, and the pin keeps
/// the file it was showing.
///
/// This is the whole of the fault. A press is read against whatever is under the pointer at the
/// tick it lands, and a double-click that opens a folder leaves the new listing drawn exactly
/// where the hand already was — so the second press was answered with whatever file the new
/// folder happened to put there, and the pin swapped to it. The place cannot tell the two
/// apart: by the time the second press lands the folder has already changed, so where the press
/// was made and where the pointer is are one place. The hand can, because a pick in a new
/// listing is a file the hand travelled to.
///
/// Asserted on the decision rather than on the swap, because the swap needs a pin and a shell
/// to stand in: the rule is what this app decides, and everything downstream of it is `offer`.
#[test]
fn the_second_press_of_a_double_click_is_not_a_pick() {
    let tolerance = KeyboardPointerPause::default().move_threshold_px(false, 96);
    let on_the_folder = POINT { x: 400, y: 300 };
    // The new folder's listing drew a row under the hand, in the same place.
    let on_the_new_listing = POINT { x: 402, y: 301 };
    // One gesture's presses are a moment apart, and the clock is driven rather than waited on so
    // that what is being asserted is the rule and not how fast the machine this runs on is.
    let started = Instant::now();
    let second = started + Duration::from_millis(1);
    let third = second + Duration::from_millis(1);

    let mut watch = PinUpdateWatch::default();

    // The first press: the folder. A pick, and `offer` declines it — a folder is not a file
    // this app can show anything for.
    assert!(
        watch.press_is_a_pick(on_the_folder, tolerance, started),
        "the first press of a double-click is a pick of its own"
    );

    // The second, one gesture later, on the file the new folder put under the hand.
    assert!(
        !watch.press_is_a_pick(on_the_new_listing, tolerance, second),
        "a press the hand has not moved for, inside the gesture's own window, is the other half of \
         that gesture and not a pick"
    );

    // And a third, for the same reason: a triple-click is one gesture, and the second press
    // being refused must not leave the third answering on the strength of the first.
    assert!(
        !watch.press_is_a_pick(on_the_new_listing, tolerance, third),
        "a triple-click is one gesture too"
    );

    // What it does cost: a click on a file the hand reached is a pick, however soon the click
    // before it was made.
    let mut moved = PinUpdateWatch::default();
    assert!(moved.press_is_a_pick(on_the_folder, tolerance, started));
    assert!(
        moved.press_is_a_pick(POINT { x: 40, y: 140 }, tolerance, second),
        "a click on another row is a file the hand travelled to"
    );

    // And the very first press a watch sees is a pick: there is no press before it to be the
    // other half of, which is the first click after a pin is taken up.
    assert!(
        PinUpdateWatch::default().press_is_a_pick(on_the_folder, tolerance, started),
        "the first press a watch sees is a pick"
    );
}

/// A press the hand has not moved for is the other half of a gesture *while there is one to be
/// the other half of*: a double-click is two presses inside the machine's own double-click time,
/// and a click at the same spot well after it is a hand that has come back, not a third press.
///
/// This is the reported fault. A double-click opens a folder under a hand that does not move,
/// the new listing draws its rows exactly where the hand already was, and the click that picks
/// one of those rows lands on the very pixel the two presses of the double-click did. With the
/// spot alone deciding, that click is the third press of a gesture and is refused — and a pin
/// whose `press_point` was only ever a spot is refused at that pixel for good, so the preview
/// never follows the first file the user clicks in the folder it just opened.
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

    // And then the click on the file the new folder drew under the hand, which is a gesture of
    // its own: the user read the folder before reaching for anything in it. One millisecond past
    // this machine's own double-click window, measured from the press it has to be told from, so
    // the assertion holds whatever the mouse is set to rather than against a number this test
    // chose.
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

/// The first click after a pin is focused is a pick, and an answer of "the file you are
/// already looking at" is not what settles one. The timing that produces such an answer
/// belongs to the shell; the rule is this app's own (see `PinUpdateWatch::answer_click`).
#[test]
fn a_click_the_pin_already_shows_is_not_an_answer_to_that_click() {
    let showing = Path::new("D:/Pictures/one.png");
    let clicked_at = Instant::now();
    let point = POINT { x: 300, y: 180 };
    let mut watch = PinUpdateWatch::default();

    // The click tick. What a listing caught mid-click answers is the file the pin is already
    // showing, and `offer` declines that in silence — so a click given it has been given
    // nothing at all, and has to be held to be asked again. This is the arm that was missing:
    // with the hold never taken, the retry had nothing to retry.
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

    // The retry. The shell says the same thing again, and the hold survives it — but its own
    // clock does not move, because it is measured from the click: a hold re-armed here would
    // slide its window along with every tick and a click that is being spent rather than
    // answered would be held for as long as the hand stayed still over it.
    let retried_at = clicked_at + Duration::from_millis(120);
    watch.answer_click(showing, showing, false, retried_at, point);
    assert_eq!(
        watch.pending.as_ref().map(|held| held.at),
        Some(clicked_at),
        "and the hold is still the one the click took out, with its own clock"
    );

    // Case is not the difference: a listing that spells the name its own way is still
    // answering with the file on screen, and treating it as another file would swap a window
    // onto the picture it is already showing.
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

    // The shell has caught up and names the file the user actually clicked, which is the
    // answer the click was taken up for. Now the hold is given up.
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

    // Which includes a file nothing here can preview: Explorer selected it and there is
    // nothing to put in the window, so holding the click for it would ask the shell the same
    // question for as long as the hold lasts and swap nothing either way.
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

    // And a hover that settles on the file already on screen is not a click and arms
    // nothing: a hand coming to rest on what is on screen has asked for nothing, so there is
    // nothing of its own to hold on its behalf.
    watch.answer_click(showing, showing, false, retried_at, point);
    assert!(
        watch.pending.is_none(),
        "a hover on the file already shown arms no click"
    );
}

/// A click read out of the focus is the click that made it, and a listing that replaced the one
/// it was made in is not that click: a folder change would otherwise answer every one, and the
/// preview would follow the item under a parked pointer from listing to listing (see
/// `PinUpdateWatch::click_picked_item`).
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

    // The folder change, which is the case the rule is written against: the item the fresh
    // listing has put under the hand is drawn exactly where the click landed, so nothing about
    // the box can tell it — the place is what says it is not the item the click was on.
    let elsewhere = HoverLocation {
        location_url: Some("file:///D:/Pictures/2024".to_string()),
        ..clicked_in.clone()
    };
    assert!(
        !watch.click_picked_item(under_the_click, Some(&elsewhere), now),
        "an item in another folder is not the file the click was on, whatever box it is drawn in"
    );

    // A shell that described no place: which listing the item is in is not known, and a
    // comparison that cannot be made is never made in the click's favour.
    assert!(
        !watch.click_picked_item(under_the_click, None, now),
        "a place nobody answered is not the place the click was made in"
    );

    // An item the click was not on: a focus that lands beside the hand is the shell's own move.
    assert!(
        !watch.click_picked_item((0, 0, 60, 40), Some(&clicked_in), now),
        "the item has to be drawn where the click landed"
    );

    // And a click whose hold has run out is not a click any more, whatever the focus is doing.
    let mut expired = watch;
    if let Some(held) = expired.pending.as_mut() {
        held.at = now - Duration::from_millis(PIN_CLICK_RETRY_MS + 1);
    }
    assert!(
        !expired.click_picked_item(under_the_click, Some(&clicked_in), now),
        "a focus that moves after the hold is over is nobody's pick"
    );
}

/// A selection the listing holds is a pick wherever it changes in the listing watched —
/// whoever has the keyboard — and a baseline everywhere else (see
/// `PinUpdateWatch::note_selection`).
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

    // The very first sighting is a baseline, not a pick: which file the listing holds
    // before the hand does anything in it is not a file anybody picked.
    assert_eq!(
        watch.note_selection(watched.clone(), Some(one.clone()), false),
        None,
        "the first sighting baselines rather than offers"
    );
    assert_eq!(watch.sel_selected.as_deref(), Some(one.as_path()));

    // Another file selected in the same listing is the pick — by click or by key, which
    // of the two is not asked.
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

    // A fresh listing under the hand baselines again rather than offering what it
    // happens to hold: the preview does not follow a folder change.
    assert_eq!(
        watch.note_selection(elsewhere.clone(), Some(three.clone()), false),
        None,
        "a folder moved to is a fresh baseline, not a pick"
    );
    assert_eq!(watch.sel_selected.as_deref(), Some(three.as_path()));

    // ...unless a click is in hand: the click selects before the shell reports it, so a
    // selection read in a listing the watch has not seen is still that click's pick.
    let mut fresh = PinUpdateWatch::default();
    assert_eq!(
        fresh.note_selection(elsewhere.clone(), Some(three.clone()), true),
        Some(three.clone()),
        "a click's selection is that click's pick even in a new listing"
    );

    // A click the shell has not caught up with offers nothing and keeps the old answer
    // standing, so the change offers on the tick the shell reports it on.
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

/// A poll that names no file in the listing already watched is a miss rather than a
/// pick: the baseline is left standing so the next sighting of the same file is not
/// offered. This is the pin reverting to the Explorer selection after its own
/// Previous/Next walk: one transient `None` (a gap under the pointer, a UIA miss
/// while the mouse moves) cleared the baseline, and the recovery of the same file
/// read as a change.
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

    // A first sighting that is itself a miss leaves no baseline for the first file
    // to be mistaken for a change.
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

/// A rest a menu already answered is not a hover, and that is what keeps a press on a row from
/// handing the pin the file that row was covering.
///
/// The press on a menu is answered by the row it picked, and the hand does not move: the panel that
/// was under it is gone and the listing is there instead. Read as a hover, that rest offers the file
/// behind the row — a file nobody chose — and an update naming a file is what brings a pin put away
/// by that press back on it (`bring_a_put_away_pin_back`). Spent, it is a rest and nothing else until
/// the hand moves, which is when a hover is asked about again.
///
/// Asserted on the rule rather than on the tick that sets it: a tick needs a real pointer and a real
/// shell, and this is the decision that wiring only feeds.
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

/// `Pin Mode → Shortcuts → In-Focus Only` counts the listing as in focus only while the probe
/// saw an item focused in its file view and no press has since landed on the listing's chrome, an
/// empty view, another program or one of this app's own windows; a swap keeps both facts (see
/// `PinUpdateWatch::listing_item_focused`).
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

/// **A scroll with no click, key or selection-event witness reads no selection and offers
/// nothing.** The selection read is gated on the three input witnesses, and a wheel notch is no
/// witness: the first tick of a watch baselines all the tickets, and a wheel that advances after
/// it marks the selection baseline for a fresh read on the next real witness (see
/// `PinUpdateWatch::selection_witness`). A pure scroll raises no listing selection event, so its
/// ticket stays put and the wheel cannot make the pin read the row under a parked pointer.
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

/// **A scroll-only tick re-baselines the next witness instead of offering a stale selection.**
/// The baseline `sel_place`/`sel_selected` is dropped when a real witness arrives after a wheel
/// moved the list, so the next keyboard read establishes a baseline rather than offering the
/// change against a listing read before the scroll (see `PinUpdateWatch::selection_witness`).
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

/// **A key that walks the listing is a witness on its own**, with no scroll between: the selection
/// change it made is offered on the tick it is read (see `PinUpdateWatch::selection_witness` and
/// `note_selection`).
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

/// **A click event is a witness that offers the clicked selection**, even with no keyboard walk:
/// a click selects the file it lands on before the shell reports it, so the selection read on that
/// tick is the click's pick (see `PinUpdateWatch::selection_witness` and `note_selection`).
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

    // A click after a scroll still offers the clicked selection: the re-baseline drops the
    // stale place/selection, and a click's selection is offered whatever the baseline was.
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

/// **A selection event that lands after a premature keyboard read still offers the file.** A held
/// arrow key bumps the keyboard ticket when the key goes down, before Explorer has applied it to
/// the listing: the tick that reads the key sees the old selection (`file 6`) and spends the key's
/// ticket. The selection event Explorer raises once it applies the key is a witness of its own, so
/// the landed selection (`file 7`) is read and offered instead of being lost (see
/// `PinUpdateWatch::selection_witness` and `selection_events`).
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

/// **An early return before the selection read does not drop the pending witness.** The witness is
/// checked before the gates (pointer over Explorer, a place the shell can describe) and its tickets
/// are spent only once the read is made, so a selection event a tick could not read yet is still
/// due on the next tick (see `PinUpdateWatch::selection_witness_due`).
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

/// **A WinEvent witnesses a listing's selection change only from an item host and only in the
/// selection range up to `EVENT_OBJECT_SELECTIONREMOVE`.** `EVENT_OBJECT_SELECTIONWITHIN` is
/// outside that range on purpose: it can fire while the list scrolls without a different item
/// picked, and a wheel is no witness (see `PinUpdateWatch::selection_witness`). Explorer's toolbar,
/// address bar and search box are other classes, so a focus move there wakes nothing.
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
