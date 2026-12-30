use super::*;
use windows::core::w;
use windows::Win32::Foundation::{LRESULT, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, RegisterClassW, WINDOW_EX_STYLE, WNDCLASSW,
    WS_CHILD, WS_POPUP,
};

/// A press outside every window of ours lowers the standing window of ours behind the window it landed in.
/// CONTRACT: `a_press_puts_us_behind(pressed, ours, ours_stands, always_on_top, the_listing_answers) = pressed && ours_stands && !always_on_top && !ours && !the_listing_answers`. The press alone decides: no check that Explorer came to the front (a press inside the already-active listing moves no foreground).
/// The two halves are asserted apart: `press_is_inside_ours` answers whether the press landed on us (`HWND(0x3000)` is no viewer window, pin window, menu, or pin box, so `false`), and the lowering rule is about where it landed: `pressed` false or `Always On Top` true refuse it.
/// XREF: `src/shell/explorer_hook/window_state.rs::a_press_puts_us_behind`, `press_is_inside_ours`.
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

/// A press the pick road answers never lowers the pin: `a_press_puts_us_behind` receives `the_listing_answers = true`.
/// WHY: a press in the listing behind a pin that follows the listing is a pick — the picked file is offered to the pin a tick later and its raise is the answer; lowering first flashes Explorer over the pin (`src/app/seam.rs::PIN_FOLLOWS_THE_LISTING`).
/// This test covers the published-setting half of `the_pick_road_answers`: `publish_the_pin_follows_the_listing(true)` makes `the_pin_follows_the_listing()` true and `a_press_puts_us_behind(..., the_listing_answers: true)` false; the class half (`the_pick_road_answers` on a `CabinetWClass` window) is covered by `a_press_in_explorer_puts_a_detached_window_behind_it`. The fact is published, never read from config, because hook callbacks may not lock.
/// XREF: `src/shell/explorer_hook/window_state.rs::a_press_puts_us_behind`, `the_pick_road_answers`; `src/app/seam.rs::publish_the_pin_follows_the_listing`.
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

/// A detached window is no pin following the listing, so a press in File Explorer lowers it.
/// The detach clears `PIN_UP` and publishes `PIN_FOLLOWS_THE_LISTING` false (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`); every tick publishes `a_pin_follows_the_listings_picks = pin_up && updates && !detached` (`src/ui/preview_window/pin_lifecycle.rs`).
/// WHY: the old formula (`Update Preview` on and a standing window) left the fact true for a detached window, so `the_pick_road_answers` answered Explorer, `the_listing_answers` suppressed lowering, and the detached window stayed in front of the listing its arrival hold left it over.
/// The test drives seam facts directly: hidden `CabinetWClass` window, `THE_VIEWER` set to another pid (so `window_is_a_viewers` is `false`; `THE_VIEWER == 0` resolves to the current pid), `this_window_is_its_own()` (`src/app/detach.rs::this_window_is_its_own`), `publish_pin_key_owner(0xCD00, 0)`, `publish_pin_always_on_top(false)`. With the fact published true, `note_a_press_on` leaves `PIN_BEHIND_ASK` empty; with it false, the ask is the Explorer frame. Restores `owner`, `video`, `topmost`, `follows`, and `THE_VIEWER = 0`; the `Drop` guard calls `src/app/detach.rs::forget_this_window_is_its_own()`.
/// XREF: `src/shell/explorer_hook/window_state.rs::the_pick_road_answers`, `a_press_puts_us_behind`; `src/shell/wheel_input.rs::note_a_press_on`; `src/app/seam.rs::PIN_FOLLOWS_THE_LISTING`, `PIN_BEHIND_ASK`, `take_the_pin_behind_ask`.
#[test]
fn a_press_in_explorer_puts_a_detached_window_behind_it() {
    let _room = crate::ui::preview_window::tests::the_room_to_itself();

    let (owner_before, video_before) =
        crate::app::seam::the_windows_of_the_pin(crate::app::seam::the_facts());
    let topmost_before = crate::app::seam::PIN_KEYS_TOPMOST.load(Ordering::Acquire);
    let follows_before = crate::app::seam::the_pin_follows_the_listing();

    // Hidden `CabinetWClass` window. `THE_VIEWER` names another pid while the press is read, because
    // `window_is_a_viewers` resolves `THE_VIEWER == 0` to the current pid, so a window of this process
    // would read as a viewer's (see `src/app/seam.rs::window_is_a_viewers`).
    // SAFETY: the window is this test's own, created off-screen and never shown; destroyed below.
    let explorer = unsafe { a_window(w!("CabinetWClass"), None) };
    crate::app::seam::note_the_viewer_process(std::process::id().wrapping_add(1));
    assert!(
        !press_is_inside_ours(explorer, POINT { x: 4, y: 4 }),
        "the press lands in File Explorer, not in a window of ours"
    );

    // The process is a detached window, as `detach_the_pinned_window` leaves it; `PIN_UP` is cleared
    // with the detach, so the standing window is published through `PIN_KEYS_OWNER` alone. `Drop`
    // guard below resets the process-wide detach state through `forget_this_window_is_its_own`.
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

    // Old publication (window standing while `Update Preview` is on): a press in Explorer reads as a
    // pick, so `the_pick_road_answers` answers and `note_a_press_on` asks nothing to go behind.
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

    // Detached publication: the fact is down (written by the detach and kept down every tick), so the
    // press takes the lowering road and asks for the Explorer frame.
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

    // SAFETY: the window is this test's own and is never shown.
    unsafe {
        let _ = DestroyWindow(explorer);
    }
    crate::app::seam::publish_pin_key_owner(owner_before, video_before);
    crate::app::seam::publish_pin_always_on_top(topmost_before);
    crate::app::seam::publish_the_pin_follows_the_listing(follows_before);
    crate::app::seam::note_the_viewer_process(0);
}

/// The pin key's bound mouse button is the pin key, never a pick click.
/// CONTRACT: `a_press_is_a_pick_button(vk, pin_mouse_buttons)` is true iff `vk` is `VK_LBUTTON`/`VK_RBUTTON`/`VK_MBUTTON` and `vk.0 as i32` is not in `pin_mouse_buttons` (per-chord slots: `0` = unbound slot, never a button; empty slice = all three pick). Left and right always pick; a middle button still picks when no chord binds it.
/// INVARIANT: mouse press bits are read only on a pinned tick (`src/shell/explorer_hook/input.rs::mouse_buttons`), so the button press that raised a pin can still be set on the first pinned tick after `PIN_UP`; read as a pick it sends `PreviewMessage::PinPress`/`PinNoPick` (`src/app/seam.rs::PreviewMessage`) after that same press (`FocusMoveInput.clicked`, `src/shell/explorer_hook/input.rs::FocusMoveInput`), lowering the pin behind the listing or cutting the arrival hold to a pick's grace. The mouse-hook click event already excludes a pin-key button.
/// XREF: `src/shell/explorer_hook/input.rs::a_press_is_a_pick_button`, `src/shell/key_input.rs::a_mouse_button_is_the_pin_key`.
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

/// `press_is_ours_for_closing(is_our_window, in_pin_box, pin_stands_over_the_window) = is_our_window || (in_pin_box && pin_stands_over_the_window)`.
/// A window of ours by process or pin handle answers at once. A point inside the pin's box is ours only while `a_pin_window_stands_over` finds the published owner (`PIN_KEYS_OWNER`) above the window the hit test named; another program covering the box makes `press_counts_elsewhere` true, which closes a pin that never held the focus under `Out of Focus -> Close` (`src/ui/preview_window/pin_lifecycle.rs::a_press_elsewhere_closes_the_pin`).
/// XREF: `src/shell/explorer_hook/window_state.rs::press_is_ours_for_closing`, `press_counts_elsewhere`, `a_pin_window_stands_over`; `src/shell/wheel_input.rs::note_a_press_on`.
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

/// A point inside a dead block's stale pin box is still a pick for the live pin.
/// INVARIANT: `preview_window_rect()` and `pin_button_covers()` ask `the_pin_block()` (`PIN_UP` set) first, so a block that published a box with no pin up (a dead viewer block, or a viewer that left the ring with its detached window) cannot shadow the standing pin's box or buttons. Without that order every click inside the stale rectangle reads as `on_the_pin`, refusing the pick for the rest of the run.
/// `with_a_stale_block_and_a_live_pin` puts the stale box/button in block 0 (dead owner) and the live box with `NO_REGION` buttons in block 1 (`PIN_UP` true); the press point is inside the stale box and outside the live one.
/// XREF: `src/app/seam.rs::with_a_stale_block_and_a_live_pin`, `preview_window_rect`, `pin_button_covers`, `the_pin_block`; `src/shell/explorer_hook/window_state.rs::press_is_on_the_pin`, `press_is_the_pins_chrome`.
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

/// A press on a window of ours is the pin being used, not the listing behind it: `ours = true` refuses `a_press_puts_us_behind` whatever `Always On Top` says.
/// Windows answering `press_is_inside_ours`: the pin's own chrome, bubble, menu, film host, page, and taskbar stand-in (see `preview_window_is_at`, `is_our_own_window`, `press_is_inside_ours`).
/// XREF: `src/shell/explorer_hook/window_state.rs::a_press_puts_us_behind`, `press_is_inside_ours`.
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

/// The press road reads three facts the preview loop publishes each tick, never the configuration (hook callbacks may not lock): `PIN_KEYS_OWNER`/`PIN_KEYS_VIDEO` (`a_window_of_ours_stands` = `PIN_KEYS_OWNER != 0`), `PIN_WINDOW_BOX` (`preview_window_rect`), and `PIN_KEYS_TOPMOST` (`our_window_stands_over_everything`).
/// CONTRACT: `press_is_inside_ours` is the broad question. `is_our_own_window` answers for a viewer's windows and for a browser page inside `ENGINE_HWND` (`IsChild`); a pin's film is drawn by mpv in another process, so `the_pin_of_the_window` (`PIN_KEYS_VIDEO`) answers that half. A film host answers `HTTRANSPARENT` so `WindowFromPoint` over the pin's picture names the listing behind it; a point inside `PIN_WINDOW_BOX` answers instead.
/// A detached window publishes `PIN_KEYS_OWNER` with `PIN_UP` false and still counts as standing, which is why the press road asks the owner and not `PIN_UP`; with no owner `note_a_press` (`src/shell/wheel_input.rs::note_a_press`) returns after one atomic (`!a_window_of_ours_stands()`).
/// One test for all three facts so none is written while another is read (`the_room_to_itself`); saves and restores `PIN_KEYS_OWNER`/`PIN_KEYS_VIDEO`, `PIN_KEYS_TOPMOST`, `PIN_UP`, and `PIN_WINDOW_BOX`.
/// XREF: `src/shell/explorer_hook/window_state.rs::press_is_inside_ours`, `is_our_own_window`, `a_window_of_ours_stands`, `our_window_stands_over_everything`; `src/app/seam.rs::PIN_WINDOW_BOX`, `PIN_KEYS_OWNER`, `PIN_KEYS_TOPMOST`, `ENGINE_HWND`, `the_pin_of_the_window`.
#[test]
fn the_press_road_reads_what_the_preview_loop_publishes() {
    let _room = crate::ui::preview_window::tests::the_room_to_itself();
    let film = HWND(0xAB01 as *mut _);
    let (owner_before, video_before) =
        crate::app::seam::the_windows_of_the_pin(crate::app::seam::the_facts());
    let topmost_before = crate::app::seam::PIN_KEYS_TOPMOST.load(Ordering::Acquire);
    let standing_before = crate::app::seam::PIN_UP.load(Ordering::Acquire);

    // A detached window publishes a key owner with `PIN_UP` false: `a_window_of_ours_stands()` asks
    // `PIN_KEYS_OWNER`, not `PIN_UP`. A gate written against `PIN_UP` would ask nothing for the one
    // window that is nobody's preview and still a window of ours standing over the desktop.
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

    // The hit test under a pin is not the answer: a film host answers `HTTRANSPARENT` so
    // `WindowFromPoint` over the pin's picture names the listing behind it, and a press read as that
    // listing's puts the pin behind its own picture. `PIN_WINDOW_BOX` (`preview_window_rect`) answers
    // instead: `(150, 150)` inside the box is ours, `(350, 150)` outside is not.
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

/// Test-owned window in `class`, created off-screen at `(-32000, -32000)` 320x240 and never shown: `WS_CHILD` when `parent` is `Some`, else `WS_POPUP`.
/// SAFETY: caller must `DestroyWindow` the returned HWND (children die with their parent); `DefWindowProcW` answers messages this class never handles.
unsafe fn a_window(class: windows::core::PCWSTR, parent: Option<HWND>) -> HWND {
    unsafe extern "system" fn an_empty_window(
        hwnd: HWND,
        msg: u32,
        wparam: WPARAM,
        lparam: LPARAM,
    ) -> LRESULT {
        // SAFETY: the default procedure answers a message this window's own class never handles.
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

/// A page is drawn by the browser's own windows, not by a viewer process's: `is_our_own_window` answers for the engine window (`ENGINE_HWND`) and any `IsChild` of it, so a press on a page inside the engine is ours and does not lower the pin behind its own page.
/// The test publishes `ENGINE_HWND` = a test-owned parent window, makes a `WS_CHILD` page under it (both class `rhp-press-road-test-window`), checks `IsChild(engine, page)`, asserts `press_is_inside_ours(page, ...)`, then restores `ENGINE_HWND` and destroys page then engine.
/// XREF: `src/shell/explorer_hook/window_state.rs::is_our_own_window`, `press_is_inside_ours`; `src/app/seam.rs::ENGINE_HWND`.
#[test]
fn a_press_inside_the_page_we_draw_in_is_ours() {
    let before = crate::app::seam::ENGINE_HWND.load(Ordering::Acquire);
    let class = w!("rhp-press-road-test-window");
    // SAFETY: every window here is this test's own, created off-screen, and destroyed below.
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

    // SAFETY: the windows are this test's own and are never shown.
    unsafe {
        let _ = DestroyWindow(page);
        let _ = DestroyWindow(engine);
    }
}
