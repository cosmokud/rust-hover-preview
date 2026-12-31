//! Raising a pinned engine page waits for the page: a pin whose engine kind has published no page
//! is a band the Shell fills with the source window's default application icon. The gate is
//! `src/ui/preview_window/pin_lifecycle.rs::the_pins_page_is_on_the_screen` (engine kinds only:
//! `webview_preview::is_showing() && webview_preview::showing_path() == pinned_path()`), enforced
//! in `pin_lifecycle.rs::show_pinned_window` and, for new registrations,
//! `src/ui/preview_window/pin_page_thumbnail.rs::the_page_was_placed` via `registration_is_owed`.

use super::*;

/// Off-screen coordinate for a test's pin window, so nothing else in the suite can see it; a test
/// window on a display is picked by the film source picker
/// (`src/ui/preview_window/tests.rs::a_window_of_the_suite_outlived_its_test`).
const NOWHERE: i32 = -32000;

/// CONTRACT: `pin_lifecycle::the_pins_page_is_on_the_screen` is false for an engine kind
/// (`MediaType::is_engine`: `EngineSvg` | `EngineFont`) until `webview_preview::is_showing()` and
/// `webview_preview::showing_path() == pinned_path()`. The gate is the engine's published file, not
/// the browser window's existence: a created browser that has navigated nowhere is drawn by the
/// Shell as its window icon. Every non-engine kind (app-held frame: StaticImage, card, video,
/// design, ...) and the no-pin (hover) case return true immediately.
/// XREF: `src/ui/preview_window/pin_lifecycle.rs::the_pins_page_is_on_the_screen`,
/// `src/engines/webview_preview/api.rs::{is_showing, showing_path, stand_the_shown_document_in}`.
#[test]
fn a_pin_of_a_page_is_held_back_until_the_page_is_on_the_screen() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_own = pin_is_its_own_window();

    let page = Path::new("a pinned page.html");
    let drawing = Path::new("a pinned drawing.svg");

    for (path, kind) in [
        (page, MediaType::EngineSvg),
        (page, MediaType::EngineFont),
        (drawing, MediaType::EngineSvg),
    ] {
        let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
        pin.path = path.to_path_buf();
        stand_pin(Some(pin));
        pin_stands_in_its_own_window(true);
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            let mut media = create_loading_media(320, 240);
            media.media_type = kind;
            *current = Some(media);
        }

        // A browser with a window and nothing in it: the engine has published no file at all.
        webview_preview::stand_the_shown_document_in(None);
        assert!(
            !the_pins_page_is_on_the_screen(),
            "{kind:?} of {path:?} is held back until the engine names the file its window is showing"
        );

        // And a page arriving for another file is the same answer: what is on screen is not this pin's.
        webview_preview::stand_the_shown_document_in(Some(Path::new("another page.html")));
        assert!(
            !the_pins_page_is_on_the_screen(),
            "a page the engine is showing for a file the pin is not on is no page of this pin's"
        );

        // The page in hand: the pin is the window that frames it.
        webview_preview::stand_the_shown_document_in(Some(path));
        assert!(
            the_pins_page_is_on_the_screen(),
            "{kind:?} of {path:?} is raised on the page the engine has published"
        );
    }

    // StaticImage is not an engine kind: `the_pins_page_is_on_the_screen` is true with no page
    // published at all.
    let picture = Path::new("a pinned picture.png");
    let mut pin = overlay_pin((100, 80, 420, 320), PinChrome::always());
    pin.path = picture.to_path_buf();
    stand_pin(Some(pin));
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(320, 240);
        media.media_type = MediaType::StaticImage;
        *current = Some(media);
    }
    webview_preview::stand_the_shown_document_in(None);
    assert!(
        the_pins_page_is_on_the_screen(),
        "a picture pin is its own window's to draw, so it is never held back for a page"
    );

    // Nothing pinned at all is the same answer, which is the hover's road: it asks nothing of this.
    stand_pin(None);
    webview_preview::stand_the_shown_document_in(None);
    assert!(
        the_pins_page_is_on_the_screen(),
        "no pin is no page to wait for"
    );

    webview_preview::stand_the_shown_document_in(None);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
    stand_pin(previous_pin);
}

/// CONTRACT (window half, proved here): `show_pinned_window` returns early and traces
/// "pin window: waiting for the page of ..." (no "show hwnd" line) while
/// `the_pins_page_is_on_the_screen()` is false, and shows the window once the page is published.
/// The registration half lives in `src/ui/preview_window/pin_page_thumbnail.rs`:
/// `the_page_was_placed` -> `registration_is_owed` refuses a NEW registration for a page not on
/// screen but keeps a standing one (a walk between two pages never empties the band), covered by
/// `pin_page_thumbnail.rs::tests::a_registration_waits_for_the_page_and_a_standing_one_is_kept`.
#[test]
fn the_window_and_the_registration_are_owed_the_page_rather_than_the_wait() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_own = pin_is_its_own_window();
    let previous_window = pin_real_window::real_pin_window();

    let page = Path::new("a heldback page.html");
    let mut pin = overlay_pin(
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        PinChrome::always(),
    );
    pin.path = page.to_path_buf();
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    // Pin window created at NOWHERE off-screen: `stand_real_pin_window_for_a_test(None)` clears the
    // saved handle so `real_pin_window_at` builds a fresh pin window at the box. A test window on a
    // display would be seen by the rest of the suite; the film source picker prefers the largest
    // visible window (`src/ui/preview_window/tests.rs::a_window_of_the_suite_outlived_its_test`).
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(320, 240);
        media.media_type = MediaType::EngineSvg;
        *current = Some(media);
    }
    webview_preview::stand_the_shown_document_in(None);
    let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
    let pin_hwnd = unsafe {
        pin_real_window::stand_real_pin_window_for_a_test(None);
        pin_real_window::real_pin_window_at(box_).expect("the pin's own window")
    };

    pin_trace::clear_noted();
    // SAFETY: `pin_hwnd` is this test's own live pin window; `show_pinned_window` only touches that
    // window and the pin state.
    unsafe { show_pinned_window(pin_hwnd) };
    assert!(
        !unsafe { IsWindowVisible(pin_hwnd) }.as_bool(),
        "a pin whose page is not on the screen is not a window on the screen: what its band would hold \
         is the Shell's picture of a page that has presented nothing, which is the source's icon"
    );
    let trace = pin_trace::noted_lines();
    assert!(
        trace
            .iter()
            .any(|line| line.starts_with("pin window: waiting for the page of")),
        "and the wait is written down as the wait it is: {trace:?}"
    );
    assert!(
        !trace.iter().any(|line| line.starts_with("show hwnd")),
        "no show of it was made at all: {trace:?}"
    );

    // The page in hand, and the same ask puts the window up with the page in its band.
    webview_preview::stand_the_shown_document_in(Some(page));
    // SAFETY: as above (`pin_hwnd` is this test's live pin window).
    unsafe { show_pinned_window(pin_hwnd) };
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool(),
        "a pin whose page is on the screen is the window that frames it"
    );

    // SAFETY: `take_the_strips_down` destroys the caption strips/popups of this pin's show and
    // `DestroyWindow` destroys the test's own pin window; the state written above is restored below.
    unsafe {
        pin_chrome_strips::take_the_strips_down();
        let _ = DestroyWindow(pin_hwnd);
    }
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    webview_preview::stand_the_shown_document_in(None);
    pin_stands_in_its_own_window(previous_own);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
    stand_pin(previous_pin);
}
