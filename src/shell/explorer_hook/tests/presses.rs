use super::*;
use windows::core::w;
use windows::Win32::Foundation::{LRESULT, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, RegisterClassW, WINDOW_EX_STYLE, WNDCLASSW,
    WS_CHILD, WS_POPUP,
};

/// **A press outside every window of ours puts it behind the window it landed in**, and the press is the
/// whole of the question: nothing here asks whether Explorer came to the front, which is the transition a
/// press inside a listing never makes (see `a_press_puts_us_behind`).
///
/// The two halves are asserted apart because they answer different questions: the rule is about where a
/// press landed, and `press_is_inside_ours` is about whether it landed on us.
#[test]
fn a_press_outside_our_windows_puts_us_behind_them() {
    let elsewhere = press_is_inside_ours(HWND(0x3000 as *mut _), POINT { x: 4, y: 4 });
    assert!(
        !elsewhere,
        "a window that is neither a viewer's, the pin's menu's nor a page's is not one of ours"
    );
    assert!(
        a_press_puts_us_behind(true, elsewhere, true, false, false),
        "so the press that landed in it is the press the pin goes behind — a listing's tree, its rows, \
         the gap between them, another program and the desktop are all this one answer"
    );
    assert!(
        !a_press_puts_us_behind(false, elsewhere, true, false, false),
        "and no press is the press that asks for anything"
    );
    assert!(
        !a_press_puts_us_behind(true, elsewhere, true, true, false),
        "Always On Top is never put behind by a press: the setting keeps the band it holds"
    );
}

/// **And a press the pick road is going to answer is no press of this road's.** The press that lands in
/// the listing behind a pin following that listing is a pick, and the file it named is offered to the pin
/// a tick later, with the raise that comes of it — so the pin must not be put behind the listing first,
/// which is the Explorer window the user sees flash over the pin and back (see `a_press_puts_us_behind`).
///
/// The two halves of the answer are asked here as they are asked on the press road: the class of the
/// window is `the_pick_road_answers`'s own question and is asserted beside it, and the setting's answer is
/// the published fact rather than the configuration, which a hook callback may not lock.
#[test]
fn a_press_the_pick_road_answers_does_not_put_us_behind() {
    let _room = crate::ui::preview_window::tests::the_room_to_itself();
    let follows_before = crate::app::seam::the_pin_follows_the_listing();

    crate::app::seam::publish_the_pin_follows_the_listing(true);
    assert!(
        crate::app::seam::the_pin_follows_the_listing(),
        "a pin that follows the listing is the pin a pick is about"
    );
    assert!(
        !a_press_puts_us_behind(true, false, true, false, true),
        "so a press in its listing asks for nothing here: the pin is shown the file the press picked, \
         and a pin put behind that listing first is the flash this is written against"
    );
    assert!(
        a_press_puts_us_behind(true, false, true, false, false),
        "and a press no pick road answers is the press the pin goes behind, exactly as it always has"
    );

    crate::app::seam::publish_the_pin_follows_the_listing(follows_before);
}

/// **A detached window is no pin following the listing, so a press in File Explorer puts it behind.**
///
/// A window of its own has left the pin's business — `PIN_UP` is cleared with the detach — and from then
/// on a press in a listing names no file for it to follow. While the published fact still said it did
/// (`Update Preview` on and a window standing, which was the old formula), the press road read the press
/// as a pick: `the_pick_road_answers` answered the Explorer window, `the_listing_answers` suppressed the
/// lowering, and the detached window stayed over the listing its arrival hold had just left it in front
/// of (see `a_press_puts_us_behind` and `app::seam::PIN_FOLLOWS_THE_LISTING`).
#[test]
fn a_press_in_explorer_puts_a_detached_window_behind_it() {
    let _room = crate::ui::preview_window::tests::the_room_to_itself();

    let (owner_before, video_before) =
        crate::app::seam::the_windows_of_the_pin(crate::app::seam::the_facts());
    let topmost_before = crate::app::seam::PIN_KEYS_TOPMOST.load(Ordering::Acquire);
    let follows_before = crate::app::seam::the_pin_follows_the_listing();

    // A hidden window of File Explorer's class. `THE_VIEWER` names another process while the press is
    // read, because a window of this process's own is a viewer's while nobody is noted (see
    // `app::seam::window_is_a_viewers`), and the press road asks whether the press landed in one of ours.
    // Safety: the window is this test's own, made hidden where no display is, and put away below.
    let explorer = unsafe { a_window(w!("CabinetWClass"), None) };
    crate::app::seam::note_the_viewer_process(std::process::id().wrapping_add(1));
    assert!(
        !press_is_inside_ours(explorer, POINT { x: 4, y: 4 }),
        "the press lands in File Explorer, not in a window of ours"
    );

    // **The process is a window of its own, as the detach leaves it**, and `Update Preview` is on. The
    // press road reads the published fact, never the configuration; `PIN_UP` is cleared with the detach,
    // so the standing window is published through the key owner alone.
    crate::app::detach::this_window_is_its_own();
    struct AWindowOfItsOwnNoLonger;
    impl Drop for AWindowOfItsOwnNoLonger {
        fn drop(&mut self) {
            crate::app::detach::forget_this_window_is_its_own();
        }
    }
    let _detached = AWindowOfItsOwnNoLonger;
    crate::app::seam::publish_pin_key_owner(0xCD00, 0);
    crate::app::seam::publish_pin_always_on_top(false);

    // The old publication — a window standing while `Update Preview` is on — read a press in Explorer as
    // a pick and suppressed the lowering.
    crate::app::seam::publish_the_pin_follows_the_listing(true);
    assert!(
        the_pick_road_answers(explorer),
        "a press in Explorer is a pick while the fact says a pin follows the listing"
    );
    assert!(
        !a_press_puts_us_behind(true, false, true, false, true),
        "and the listing's answer is what kept the window from going behind"
    );
    let _ = crate::shell::wheel_input::note_a_press_on(explorer, POINT { x: 4, y: 4 });
    assert_eq!(
        crate::app::seam::take_the_pin_behind_ask(),
        None,
        "so the old fact asks nothing for a press in Explorer"
    );

    // **The detached publication — the fact down, as the detach writes it and every tick keeps it** —
    // leaves the press to the lowering road.
    crate::app::seam::publish_the_pin_follows_the_listing(false);
    assert!(
        !the_pick_road_answers(explorer),
        "a detached window follows no listing, with `Update Preview` on"
    );
    let ours = crate::shell::wheel_input::note_a_press_on(explorer, POINT { x: 4, y: 4 });
    assert!(
        !ours,
        "the press in Explorer is not a press on a window of ours"
    );
    assert_eq!(
        crate::app::seam::take_the_pin_behind_ask(),
        Some(explorer.0 as isize),
        "the detached window is asked to go behind the Explorer window the press landed in"
    );

    // Safety: the window is this test's own and is never shown.
    unsafe {
        let _ = DestroyWindow(explorer);
    }
    crate::app::seam::publish_pin_key_owner(owner_before, video_before);
    crate::app::seam::publish_pin_always_on_top(topmost_before);
    crate::app::seam::publish_the_pin_follows_the_listing(follows_before);
    crate::app::seam::note_the_viewer_process(0);
}

/// **The pin key's own mouse button is the pin key, not a click on the listing.** The press bit
/// of a mouse button is read only on a pinned tick, so the middle press that took a pin up is
/// still standing on the first pinned tick after `PIN_UP`; read as a click it sends the pick road
/// after the very press that raised the pin — the pin is lowered behind the listing, or its
/// arrival hold is cut to a pick's grace (see `FocusMoveInput.clicked`, `PreviewMessage::PinPress`
/// and `the_pin_keys_own_mouse_button_is_no_pick_click`).
///
/// The left and right buttons stay pick clicks whatever the pin key is, and a middle button is
/// still a pick click when the pin key is bound to a key rather than to the mouse — the rule is
/// the bound button's and not one list's.
#[test]
fn the_pin_keys_own_mouse_button_is_no_pick_click() {
    let mouse3 = [VK_MBUTTON.0 as i32];

    assert!(
        !a_press_is_a_pick_button(VK_MBUTTON, &mouse3),
        "the middle button the pin key is bound to is the pin key, not a pick"
    );
    assert!(
        a_press_is_a_pick_button(VK_LBUTTON, &mouse3),
        "the left button still picks with the pin key on the middle one"
    );
    assert!(
        a_press_is_a_pick_button(VK_RBUTTON, &mouse3),
        "and so does the right button"
    );
    assert!(
        a_press_is_a_pick_button(VK_MBUTTON, &[]),
        "a middle button no pin key is bound to is a pick click exactly as it always was"
    );
    assert!(
        a_press_is_a_pick_button(VK_MBUTTON, &[0]),
        "and an unbound slot of the pin's table is no button"
    );
}

/// A press inside the pin's box is the pin's only while the pin stands over the window the
/// hit test named: a window of ours by process or pin handle answers at once, and another
/// program covering the pin's box leaves the pin behind it, so the press counts elsewhere and
/// closes a pin that never held the focus (see `press_counts_elsewhere` and
/// `a_press_elsewhere_closes_the_pin`).
#[test]
fn a_press_in_the_pins_box_counts_as_ours_only_while_the_pin_stands_over_it() {
    assert!(
        press_is_ours_for_closing(true, false, false),
        "a window of ours is ours wherever it stands"
    );
    assert!(
        press_is_ours_for_closing(true, true, false),
        "and so is one inside the pin's box even when the pin is behind another window"
    );
    assert!(
        press_is_ours_for_closing(false, true, true),
        "a box the pin stands over is the pin's, which is what answers a film's transparent hit test"
    );
    assert!(
        !press_is_ours_for_closing(false, true, false),
        "but a box another program covers is the other program's, not the pin's"
    );
    assert!(
        !press_is_ours_for_closing(false, false, true),
        "and a point outside the box is nobody's of ours whatever the z-order says"
    );
}

/// **A click inside a dead block's old pin box is still a pick.** The box a press is measured
/// against is the standing pin's (`the_pin_block`), not a block that published a box and no pin:
/// the stale rectangle a detached window left behind used to classify every click inside it as
/// `on_the_pin`, refusing the pick for the rest of the run.
#[test]
fn a_click_inside_a_stale_blocks_pin_box_is_still_a_pick() {
    let stale = (100, 100, 300, 200);
    let live = (500, 500, 700, 600);
    let point = POINT { x: 150, y: 150 };
    assert!(
        point_in_box(point, stale),
        "the point is inside the stale box"
    );
    assert!(!point_in_box(point, live), "and outside the live pin's box");

    crate::app::seam::with_a_stale_block_and_a_live_pin(stale, live, || {
        let pin_box = preview_window_rect();
        assert_eq!(
            pin_box,
            Some(live),
            "the press is measured against the standing pin's box"
        );
        let on_the_pin = press_is_on_the_pin(true, point, pin_box);
        assert!(
            !on_the_pin,
            "a press inside the dead block's old box is not a press on the pin"
        );
        let on_a_pin_button = pin_button_covers((point.x, point.y));
        assert!(
            !on_a_pin_button,
            "and the dead block's stale buttons do not make it the pin's chrome"
        );
        let pick = !press_is_the_pins_chrome(true, on_a_pin_button)
            && !on_the_pin
            && press_is_a_listing(true, false, false, false, false)
            && !press_is_the_pins_own_gesture(true, false);
        assert!(pick, "so the click is read as a pick of the listing");
    });
}

/// **A press on a window of ours is the pin being used**, not the listing behind it being worked in: the
/// pin's own chrome, its bubble, its menu, its film's host, its page, its stand-in. Nothing is asked.
#[test]
fn a_press_inside_our_own_windows_asks_for_nothing() {
    assert!(
        !a_press_puts_us_behind(true, true, true, false, false),
        "the press that landed on us is not the press that goes behind anything"
    );
    assert!(
        !a_press_puts_us_behind(true, true, true, true, false),
        "and Always On Top answers the same way, for the other of its two reasons"
    );
}

/// **And the answer to "inside one of ours" is the broad one.** A pin's film is drawn by mpv in a window
/// of its own process, so the viewer's process alone answers no for it — and a press on the pin's own
/// picture would then put the pin behind that picture. `is_our_own_window` is the listing's question and
/// answers for a viewer's windows and for the browser's page inside the engine's; the pin's player window
/// is the half beside it (see `the_pin_of_the_window`).
///
/// The `Always On Top` flag is the other fact the press road reads, and it is read from what the preview
/// loop publishes rather than from the configuration, which a hook callback may not lock (see
/// `our_window_stands_over_everything`).
///
/// One test for the three published facts, so that none of them is written while another is read.
#[test]
fn the_press_road_reads_what_the_preview_loop_publishes() {
    let _room = crate::ui::preview_window::tests::the_room_to_itself();
    let film = HWND(0xAB01 as *mut _);
    let (owner_before, video_before) =
        crate::app::seam::the_windows_of_the_pin(crate::app::seam::the_facts());
    let topmost_before = crate::app::seam::PIN_KEYS_TOPMOST.load(Ordering::Acquire);
    let standing_before = crate::app::seam::PIN_UP.load(Ordering::Acquire);

    // **A window of its own publishes a key owner and no pin of the run's**, which is why the press road
    // asks the owner and not `PIN_UP`: a detached window has had `PIN_UP` cleared with the detach, and a
    // gate written against it would ask nothing for the one window that is nobody's preview and still a
    // window of ours standing over the desktop.
    crate::app::seam::publish_pin_key_owner(0xAB00, 0xAB01);
    crate::app::seam::PIN_UP.store(false, Ordering::Release);
    assert!(
        a_window_of_ours_stands(),
        "a standing window is standing whatever the run calls it"
    );

    assert!(
        !is_our_own_window(film),
        "mpv's window is not the viewer's process and is not the listing's own"
    );
    assert!(
        press_is_inside_ours(film, POINT { x: 4, y: 4 }),
        "and it is a window of ours all the same: the press on the pin's film is the pin's"
    );

    // **And the hit test under a pin is not what answers for it.** A film's host answers `HTTRANSPARENT`
    // so the press reaches the pin's chrome, so the window `WindowFromPoint` names over the pin's own
    // picture is the listing the pin was fitted over — read as that listing's, a press on the pin's
    // picture puts the pin behind its own picture. The box the pin's window stands in answers instead.
    let box_before = crate::app::seam::preview_window_rect();
    crate::app::seam::PIN_WINDOW_BOX.publish(Some((100, 100, 300, 200)));
    assert!(
        press_is_inside_ours(HWND(0x3000 as *mut _), POINT { x: 150, y: 150 }),
        "a point inside the pin's own box is the pin's, whatever the hit test names under it"
    );
    assert!(
        !press_is_inside_ours(HWND(0x3000 as *mut _), POINT { x: 350, y: 150 }),
        "and one outside it is not"
    );
    crate::app::seam::PIN_WINDOW_BOX.publish(box_before);

    crate::app::seam::publish_pin_always_on_top(true);
    assert!(
        !a_press_puts_us_behind(
            true,
            press_is_inside_ours(HWND(0x3000 as *mut _), POINT { x: 4, y: 4 }),
            a_window_of_ours_stands(),
            our_window_stands_over_everything(),
            false
        ),
        "Always On Top is never put behind by a press: the setting keeps the band it holds"
    );

    crate::app::seam::publish_pin_key_owner(0, 0);
    assert!(
        !a_window_of_ours_stands(),
        "and with no window of ours standing a press on the desktop costs one atomic and asks nothing"
    );

    crate::app::seam::publish_pin_key_owner(owner_before, video_before);
    crate::app::seam::publish_pin_always_on_top(topmost_before);
    crate::app::seam::PIN_UP.store(standing_before, Ordering::Release);
}

/// A window of this test's own, shown nowhere: the tests below are about a tree of windows and not about a
/// pixel of one.
///
/// Safety: the caller puts every window it makes away, and none is ever shown.
unsafe fn a_window(class: windows::core::PCWSTR, parent: Option<HWND>) -> HWND {
    unsafe extern "system" fn an_empty_window(
        hwnd: HWND,
        msg: u32,
        wparam: WPARAM,
        lparam: LPARAM,
    ) -> LRESULT {
        // Safety: the default procedure answers a message this window's own class never handles.
        unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
    }

    let instance = GetModuleHandleW(None).expect("this module");
    let wc = WNDCLASSW {
        lpfnWndProc: Some(an_empty_window),
        hInstance: instance.into(),
        lpszClassName: class,
        ..Default::default()
    };
    let _ = unsafe { RegisterClassW(&wc) };

    let style = if parent.is_some() { WS_CHILD } else { WS_POPUP };
    unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE::default(),
            class,
            w!(""),
            style,
            -32000,
            -32000,
            320,
            240,
            parent.unwrap_or_default(),
            None,
            None,
            None,
        )
    }
    .expect("a window of the test's own")
}

/// **A page is drawn by the browser's own windows, which are nobody's preview's process.** The engine's
/// window is the viewer's; a page inside it is the browser's, so the viewer's process alone answers no for
/// it — and a press on a page the user is reading would be a press that puts the pin behind its own page
/// (see `is_our_own_window`, which asks `IsChild` for exactly this).
#[test]
fn a_press_inside_the_page_we_draw_in_is_ours() {
    let before = crate::app::seam::ENGINE_HWND.load(Ordering::Acquire);
    let class = w!("rhp-press-road-test-window");
    // Safety: every window here is this test's own, made where no display is, and put away below.
    let (engine, page) = unsafe {
        let engine = a_window(class, None);
        let page = a_window(class, Some(engine));
        (engine, page)
    };

    crate::app::seam::ENGINE_HWND.store(engine.0 as isize, Ordering::Release);
    assert!(
        unsafe { IsChild(engine, page) }.as_bool(),
        "the page stands inside the engine's window, which is the whole of the test"
    );
    assert!(
        press_is_inside_ours(page, POINT { x: 4, y: 4 }),
        "and a press on it is a press on ours: the pin's own page is not a place to go behind"
    );
    crate::app::seam::ENGINE_HWND.store(before, Ordering::Release);

    // Safety: the windows are this test's own and are never shown.
    unsafe {
        let _ = DestroyWindow(page);
        let _ = DestroyWindow(engine);
    }
}
