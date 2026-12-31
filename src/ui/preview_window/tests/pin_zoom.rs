use super::*;

// Wheel-hook message ABI: `mouseData` high word = signed notch delta, `MSLLHOOKSTRUCT::pt` = screen
// pointer, `code == HC_ACTION` = inspect. XREF: `src/shell/wheel_input.rs::wheel_hook_proc`.
use windows::core::w;
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, RECT, WAIT_OBJECT_0, WPARAM};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DestroyWindow, GetWindowRect, IsIconic, IsWindowVisible, SendMessageW,
    ShowWindow, HC_ACTION, MSLLHOOKSTRUCT, SC_MINIMIZE, SW_HIDE, SW_SHOWNOACTIVATE,
    WINDOW_EX_STYLE, WM_MOUSEWHEEL, WM_SYSCOMMAND, WS_POPUP,
};

/// Guard for the standing pin: holds the pin `take_pin_for_a_test` removed and puts it back on
/// drop (`stand_pin`, panic-safe), so a failing assertion cannot leave a pin up for the next test
/// (`src/ui/preview_window/pin_window.rs::stand_pin`).
struct PutBack(Option<PinnedPreview>);

impl Drop for PutBack {
    fn drop(&mut self) {
        stand_pin(self.0.take());
    }
}

/// Guard for `PREVIEW_HWND`: drop restores the handle the test found (panic-safe).
struct PreviewHwndPutBack(isize);

impl PreviewHwndPutBack {
    fn take() -> Self {
        Self(PREVIEW_HWND.load(Ordering::SeqCst))
    }
}

impl Drop for PreviewHwndPutBack {
    fn drop(&mut self) {
        PREVIEW_HWND.store(self.0, Ordering::SeqCst);
    }
}

/// Guard for `PIN_IS_ITS_OWN_WINDOW`: drop restores the flag the test found (panic-safe).
struct PinIsItsOwnWindowPutBack(bool);

impl PinIsItsOwnWindowPutBack {
    fn take() -> Self {
        Self(pin_is_its_own_window())
    }
}

impl Drop for PinIsItsOwnWindowPutBack {
    fn drop(&mut self) {
        pin_stands_in_its_own_window(self.0);
    }
}

/// Guard for `REAL_PIN_HWND` (`pin_real_window::stand_real_pin_window_for_a_test`): drop restores
/// the handle the test found (panic-safe), so a destroyed pin window can never be left as a stale
/// `Some(hwnd)` for `pin_chrome_occluded` (`bf3-d` #10-#13).
struct RealPinWindowPutBack(Option<HWND>);

impl RealPinWindowPutBack {
    fn take() -> Self {
        Self(pin_real_window::real_pin_window())
    }
}

impl Drop for RealPinWindowPutBack {
    fn drop(&mut self) {
        pin_real_window::stand_real_pin_window_for_a_test(self.0);
    }
}

/// Guard for `CURRENT_MEDIA`: takes the media the test found and puts it back on drop
/// (panic-safe), so the loading media this test installs (`create_loading_media`, stamped
/// `loading_start: Some`) can never leak into the next test (`bf3-d` #8).
struct CurrentMediaPutBack(Option<MediaData>);

impl CurrentMediaPutBack {
    fn take() -> Self {
        Self(CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take()))
    }
}

impl Drop for CurrentMediaPutBack {
    fn drop(&mut self) {
        if let Ok(mut media) = CURRENT_MEDIA.lock() {
            *media = self.0.take();
        }
    }
}

/// Guard for a window this test made: drop destroys it, panic-safe, so no test window outlives
/// the test.
struct DestroyWindowOnDrop(HWND);

impl Drop for DestroyWindowOnDrop {
    fn drop(&mut self) {
        // SAFETY: the handle is a window this test created and owns.
        unsafe {
            let _ = DestroyWindow(self.0);
        }
    }
}

/// DPI every zoom here is measured at: `TEST_DPI` (96). Room is `bounds()` in
/// `src/ui/preview_window/tests.rs` (1000x800 at origin); pictures are `PinFrame::Shaped`, so window
/// box == media box and keeps the picture's shape.
const DESK: u32 = TEST_DPI;

fn display() -> RecordedDisplays {
    RecordedDisplays::one_display(bounds(), DESK)
}

/// Settled plan (`pin_zoom_after`) for `notches` at `content`/`zoom` with an optional pointer; 96 DPI,
/// room `bounds()`.
fn zoomed(
    content: ScreenRegion,
    zoom: PinZoom,
    notches: f32,
    pointer: Option<(i32, i32)>,
) -> PinZoomPlan {
    pin_zoom_after(
        &PinZoomInputs {
            content,
            zoom,
            dpi: DESK,
            room: bounds(),
            pointer,
        },
        notches,
        &display(),
    )
    .expect("a notch that asks for something")
}

/// 400x300 picture at (300,250,700,550) in the 1000x800 room: 4:3 vs room 5:4, so Fit to Screen is
/// width-limited at 1000x750, leaving 25 px above and below. Centre (500,400).
fn a_picture() -> ScreenRegion {
    (300, 250, 700, 550)
}

/// `a_picture()` stepped in 1.0 notch with no pointer, then 40 more at `pointer`; returns the settled
/// cap plan.
fn at_the_cap(pointer: (i32, i32)) -> PinZoomPlan {
    let mut plan = zoomed(a_picture(), PinZoom::filling(a_picture()), 1.0, None);
    let mut content = plan.content;
    let mut zoom = plan.zoom;

    for _ in 0..40 {
        plan = zoomed(content, zoom, 1.0, Some(pointer));
        content = plan.content;
        zoom = plan.zoom;
    }

    plan
}

#[test]
fn one_notch_up_grows_the_window_about_the_pictures_own_middle() {
    // INVARIANT: one notch grows drawn 400x300 -> 440x330; window placed about its centre moves each side
    // by half the delta (+20 x, +15 y): box (280,235,720,565), pan (0,0), aspect 4:3. Below the cap the
    // picture fills the window, so pan stays 0 and the window moves about the picture's centre.
    let plan = zoomed(a_picture(), PinZoom::filling(a_picture()), 1.0, None);
    assert_eq!(plan.content, (280, 235, 720, 565));
    assert_eq!(plan.zoom.drawn, (440.0, 330.0));
    assert_eq!(plan.zoom.pan, (0.0, 0.0));
    assert_eq!(
        ((plan.content.2 - plan.content.0) as f64) / ((plan.content.3 - plan.content.1) as f64),
        4.0 / 3.0,
        "the window keeps the picture's shape"
    );

    // CONTRACT: 3.0 notches are one multiplicative step (1.1^3), not three placements: drawn 532.4x399.3,
    // quantised once per edge about centre (500,400) -> (234,200,766,600) = 532x400. Same box as three
    // 1-notch steps (the float centre is carried as `PinZoom::centre`).
    let three = zoomed(a_picture(), PinZoom::filling(a_picture()), 3.0, None);
    assert_eq!(three.content.2 - three.content.0, 532);
    assert_eq!(three.content.3 - three.content.1, 400);
}

#[test]
fn one_notch_down_shrinks_it_by_exactly_what_a_notch_up_grew_it_by() {
    // CONTRACT: zoom out divides by `PIN_ZOOM_PER_NOTCH` (`notch_step(-1.0)`), so one notch back from the
    // grown box lands exactly on `a_picture()` with drawn (400,300).
    let grown = zoomed(a_picture(), PinZoom::filling(a_picture()), 1.0, None);
    let back = zoomed(grown.content, grown.zoom, -1.0, None);

    assert_eq!(back.content, a_picture());
    assert_eq!(back.zoom.drawn, (400.0, 300.0));
}

#[test]
fn the_window_stops_growing_where_fit_to_screen_would_have_stopped_it() {
    // Cap = Fit to Screen for 4:3 in 1000x800 = 1000x750 (`pin_zoom_cap`), the largest window allowed;
    // past it the picture keeps growing inside the fixed box.
    let plan = at_the_cap((500, 400));

    assert_eq!(
        plan.content,
        (0, 25, 1000, 775),
        "the cap is the fit-to-screen box"
    );
    assert!(
        plan.zoom.drawn.0 > 4000.0,
        "the picture has gone on growing inside a window that stopped: {}",
        plan.zoom.drawn.0
    );
    assert!(
        plan.zoom.picture_box((1000, 750)).0 < 0,
        "and the window is a box the picture overhangs"
    );
}

#[test]
fn a_picture_beyond_a_fit_is_given_a_cap_of_its_own_size_rather_than_being_shrunk_to_one() {
    // Cap never shrinks a window already at/above its fit (`pin_zoom_cap` returns the current width):
    // 2000x1500 at 100% stays 2000x1500 and one + notch grows drawn to 2200x1650 inside it.
    let huge = (0, 0, 2000, 1500);
    let plan = zoomed(huge, PinZoom::filling(huge), 1.0, Some((500, 400)));

    assert_eq!(
        (
            plan.content.2 - plan.content.0,
            plan.content.3 - plan.content.1
        ),
        (2000, 1500),
        "the window holds the size it already had"
    );
    assert_eq!(plan.zoom.drawn.0, 2200.0, "and the picture grows inside it");

    // And zoom out does move that window: -1 notch gives drawn 2000/1.1 = 1818.18, placed box 1818x1364,
    // pan (0,0).
    let out = zoomed(huge, PinZoom::filling(huge), -1.0, None);
    assert_eq!(
        (out.content.2 - out.content.0, out.content.3 - out.content.1),
        (1818, 1364)
    );
    assert_eq!(out.zoom.pan, (0.0, 0.0));
}

#[test]
fn zooming_out_stops_when_the_picture_is_a_hundredth_of_the_screen() {
    // UNIT: floor width = `PIN_ZOOM_FLOOR_SHARE` (0.01) * max(room_w, room_h / shape); for 4:3 in
    // 1000x800 that is 0.01 * 800/(3/4) = 10.67 wide x 8 tall, so height hits the floor first. After 200
    // notches out: 10 <= width <= 12 and 8 <= height <= 9.
    let mut content = a_picture();
    let mut zoom = PinZoom::filling(a_picture());

    for _ in 0..200 {
        let plan = zoomed(content, zoom, -1.0, None);
        content = plan.content;
        zoom = plan.zoom;
    }

    let (width, height) = region_size(content);
    assert!(
        width >= 10 && height >= 8,
        "a picture never shrinks below a hundredth of the room: {width} by {height}"
    );
    assert!(
        width <= 12 && height <= 9,
        "and it is taken all the way down to it: {width} by {height}"
    );
    // Whole-pixel box edges, so aspect is checked to 1 px: at ~10.67x8, 11x8 is the nearest box that still
    // passes `|width - height * 4 / 3| <= 1.0`.
    assert!(
        (width as f64 - height as f64 * 4.0 / 3.0).abs() <= 1.0,
        "the shape is kept to the very end: {width} by {height}"
    );
}

#[test]
fn past_the_cap_the_anchor_is_the_pointer_rather_than_the_pictures_middle() {
    // At cap with `filling` (1000x800): +1 notch at pointer (250,400) keeps window (0,0,1000,800), grows
    // drawn to 1100x880 and anchors pan at (25,0), so the picture point under the pointer stays put
    // (otherwise a hand zooming into a face watches it walk off).
    let window = (0, 0, 1000, 800);
    let zoom = PinZoom::filling(window);
    let pointer = (250, 400);
    let plan = zoomed(window, zoom, 1.0, Some(pointer));

    assert_eq!(plan.content, window, "the window is at its cap and holds");
    assert_eq!(plan.zoom.drawn.0, 1100.0);

    // Check: box left = (1000 - 1100)/2 + pan.x = -25; centre = 525; share (250-500)/1000 maps back to
    // screen x 525 + (-0.25)*1100 = 250 == pointer within 0.01.
    let (drawn_width, _) = plan.zoom.drawn;
    let left = (1000.0 - drawn_width) / 2.0 + plan.zoom.pan.0;
    let centre = left + drawn_width / 2.0;
    let landed = centre + (pointer.0 as f32 - 500.0) / 1000.0 * drawn_width;
    assert!(
        (landed - pointer.0 as f32).abs() < 0.01,
        "the point under the pointer stayed under it: {landed} against {}",
        pointer.0
    );

    // CONTRACT: pointer at window centre (500,400) is the fixed point shared by both anchors: pan stays
    // (0,0), so zooming about the middle looks the same below and above the cap.
    let middle = zoomed(window, zoom, 1.0, Some((500, 400)));
    assert_eq!(middle.zoom.pan, (0.0, 0.0));
}

#[test]
fn a_notch_inside_the_window_never_pulls_a_picture_it_was_covering_off_one() {
    // INVARIANT: notches are counted only while the pointer is inside `PIN_ZOOM_REGION` (the pin's box),
    // so the picture must keep covering its window at every 1-notch step (initial + 11 more, 6 pointers
    // in the 400x300 picture): `picture_box(size)` has left<=0, top<=0, right>=w, bottom>=h.
    for pointer in [
        (300, 250),
        (699, 549),
        (300, 549),
        (699, 250),
        (500, 400),
        (400, 300),
    ] {
        let mut plan = zoomed(
            a_picture(),
            PinZoom::filling(a_picture()),
            1.0,
            Some(pointer),
        );

        for _ in 0..11 {
            plan = zoomed(plan.content, plan.zoom, 1.0, Some(pointer));
        }

        let box_ = plan.zoom.picture_box(region_size(plan.content));

        assert!(
            box_.0 <= 0 && box_.1 <= 0 && box_.2 >= 1 && box_.3 >= 1,
            "a picture covers its window at the cap, pointed at {pointer:?}: {box_:?}"
        );
    }
}

#[test]
fn a_notch_that_grows_the_window_with_the_picture_keeps_the_pointer_anchored() {
    // Both anchors at once: window (5,4,995,796) 990x792 (5:4) filling; 1 notch takes drawn 990 -> 1089
    // (toward > cap 1000), so the window grows to cap (0,0,1000,800) about centre (500,400) while pan
    // anchors on pointer (50,400) -> pan (45,0), box (1,-35,1090,836). CONTRACT: the share of the picture
    // left of the pointer `(pointer.x - (content.0 + left)) / drawn.0` is invariant (< 0.002).
    let window = (5, 4, 995, 796);
    let zoom = PinZoom::filling(window);
    let pointer = (50, 400);
    let under_the_pointer = |content: ScreenRegion, zoom: &PinZoom| {
        let (left, _, _, _) = zoom.picture_box(region_size(content));

        (pointer.0 - (content.0 + left)) as f32 / zoom.drawn.0
    };

    let before = under_the_pointer(window, &zoom);
    let plan = zoomed(window, zoom, 1.0, Some(pointer));

    assert_eq!(
        plan.content,
        (0, 0, 1000, 800),
        "the window is taken out to the cap"
    );
    assert_eq!(plan.zoom.picture_box((1000, 800)), (1, -35, 1090, 836));
    assert!(
        (under_the_pointer(plan.content, &plan.zoom) - before).abs() < 0.002,
        "the point of the picture under the pointer stays under it: {} against {before}",
        under_the_pointer(plan.content, &plan.zoom)
    );
}

#[test]
fn a_notch_over_the_backdrop_keeps_the_point_of_the_backdrop_under_the_pointer() {
    // Carried picture: window (0,0,1000,800), still drawn 1500x1200 pan (700,0) -> `picture_box`
    // (450,-200,1950,1000). Backdrop `zoom_background` (tray Image > Zoom Background, default Black)
    // shows down the left 450 px; pointer (200,400) is over it.
    let window = (0, 0, 1000, 800);
    let carried = PinZoom::still((1500.0, 1200.0), (700.0, 0.0), centred_on(window));
    let pointer = (200, 400);

    assert_eq!(
        carried.picture_box((1000, 800)),
        (450, -200, 1950, 1000),
        "the picture is drawn with the backdrop beside it"
    );

    let plan = zoomed(window, carried, 1.0, Some(pointer));

    // Pointer over backdrop: the anchored share is against the picture, not the window — pointer 250 px
    // left of the picture edge before -> 275 px left after x1.1 (same -1/6 share). CONTRACT: window stays
    // (0,0,1000,800), drawn (1650,1320), box (475,-260,2125,1060): a picture carried off stays off; no
    // overhang clamp pulls it back over the window (`pin_zoom_to` pan formula).
    assert_eq!(plan.content, window, "the window is at its cap and holds");
    assert_eq!(plan.zoom.drawn, (1650.0, 1320.0));
    assert_eq!(
        plan.zoom.picture_box((1000, 800)),
        (475, -260, 2125, 1060),
        "the backdrop under the pointer keeps its width, and the picture a hand carried off stays off"
    );
}

#[test]
fn a_travel_over_the_backdrop_keeps_the_point_of_the_picture_under_its_anchor() {
    // Same anchor property for a picture carried off its window: each frame re-places from the previous
    // frame's content centre + pan (`pin_zoom_to` exact centre), so bounding pan by window overhang would
    // creep the picture back over the window frame by frame. Six notches of travel at pointer (200,400):
    // share under anchor within 0.005 per frame, drawn passes 1.5x.
    let window = (0, 0, 1000, 800);
    let carried = PinZoom::still((1500.0, 1200.0), (700.0, 0.0), centred_on(window));
    let anchor = (200, 400);
    let toward = carried.drawn.0 * PIN_ZOOM_PER_NOTCH.powi(6);
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some(anchor),
    };

    // Share of picture width under the anchor: (200 - left) / drawn.0, negative because the pointer is
    // left of the picture edge (`before < -0.1`). Uses `picture_box`'s whole-pixel left, so the 0.005
    // tolerance absorbs pixel rounding (~1/1500 at 1500 px).
    let under_the_anchor = |zoom: &PinZoom| {
        let (left, _, _, _) = zoom.picture_box((1000, 800));

        (anchor.0 - left) as f32 / zoom.drawn.0
    };

    let mut zoom = carried;
    zoom.toward = toward;
    let before = under_the_anchor(&zoom);
    assert!(
        before < -0.1,
        "the point the wheel read is well beside the picture: {before}"
    );

    let mut frames = 0;

    while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
        zoom = plan.zoom;
        frames += 1;
        assert!(
            (under_the_anchor(&zoom) - before).abs() < 0.005,
            "frame {frames} moved the picture under the anchor: {} against {before}",
            under_the_anchor(&zoom)
        );
        assert!(frames < 120, "a travel of two seconds is not a travel");
    }

    assert!(
        zoom.drawn.0 > carried.drawn.0 * 1.5,
        "and the picture did travel: {} of {toward}",
        zoom.drawn.0
    );
}

#[test]
fn zooming_back_out_of_the_window_consumes_the_overhang_before_it_shrinks_it() {
    // Zoom out spends overhang first: inside = drawn 1500x1200 pan (-80,40) in window (0,0,1000,800);
    // -1 notch takes drawn to 1500/1.1 = 1363.6 while the window stays 1000x800 (cap) and pan re-anchors
    // on pointer (300,300) (`home_share` is 1.0 while overhang > 100 px). Window shrinks only once drawn <
    // cap; `home_share` scales pan to 0 over the last notch of overhang, `fills` zeroes it at the fit.
    let window = (0, 0, 1000, 800);
    let inside = PinZoom::still((1500.0, 1200.0), (-80.0, 40.0), centred_on(window));

    let first = zoomed(window, inside, -1.0, Some((300, 300)));
    assert_eq!(first.content, window, "the overhang is spent first");
    assert!(first.zoom.drawn.0 > 1000.0 && first.zoom.drawn.0 < 1500.0);
    assert_ne!(
        first.zoom.pan, inside.pan,
        "and the pointer is still the anchor"
    );

    let mut content = window;
    let mut zoom = inside;
    let mut shrunk = false;

    for _ in 0..40 {
        let plan = zoomed(content, zoom, -1.0, Some((300, 300)));
        shrunk |= plan.content != window;
        content = plan.content;
        zoom = plan.zoom;
    }

    assert!(shrunk, "the window comes down once the picture fits it");
    assert_eq!(zoom.pan, (0.0, 0.0), "a picture filling it sits nowhere");
    assert_eq!(
        zoom.picture_box(region_size(content)),
        (0, 0, region_size(content).0, region_size(content).1),
        "a picture that fits is the whole of the band it is drawn in"
    );
}

#[test]
fn a_window_shrinking_back_out_follows_itself_and_not_the_panned_picture() {
    // A shrinking window is placed about its own centre, not the carried picture's: still drawn 1500x1200
    // pan (700,0) -> box (450,-200,1950,1000) with backdrop (`zoom_background`, default Black) at left.
    // Zoom out until content shrinks: box centre must stay window centre (500,400); centring on the
    // carried picture (window centre + pan) would walk the window across the screen.
    let window = (0, 0, 1000, 800);
    let carried = PinZoom::still((1500.0, 1200.0), (700.0, 0.0), centred_on(window));
    assert_eq!(
        carried.picture_box((1000, 800)),
        (450, -200, 1950, 1000),
        "the backdrop is showing down the window's left side"
    );

    // Turn notches out over pointer (200,400) until the window first changes size (window holds while
    // drawn > cap, then shrinks); the loop breaks on that first shrinking frame, asserted after it.
    let (mut content, mut zoom) = (window, carried);
    for _ in 0..40 {
        let plan = zoomed(content, zoom, -1.0, Some((200, 400)));
        content = plan.content;
        zoom = plan.zoom;
        if content != window {
            break;
        }
    }
    assert_ne!(
        content, window,
        "the window comes down once the picture fits it"
    );
    let (before, after) = (
        ((window.0 + window.2) / 2, (window.1 + window.3) / 2),
        ((content.0 + content.2) / 2, (content.1 + content.3) / 2),
    );
    assert_eq!(
        after, before,
        "the smaller window sits about the window's own middle and not the carried picture's: \
         {after:?} against {before:?}"
    );
}

#[test]
fn a_notch_of_zero_is_no_plan_at_all() {
    // CONTRACT: `pin_zoom_after(..., 0.0, ...)` is None; the loop divides `take_pin_zoom_delta()` by
    // `WHEEL_DELTA`, so zero notches must produce no plan rather than a box.
    assert!(pin_zoom_after(
        &PinZoomInputs {
            content: a_picture(),
            zoom: PinZoom::filling(a_picture()),
            dpi: DESK,
            room: bounds(),
            pointer: None,
        },
        0.0,
        &display(),
    )
    .is_none());
}

#[test]
fn a_picture_is_drawn_on_the_whole_of_a_window_it_fills_and_inside_one_it_does_not() {
    // `PinZoom::filling(window)`: drawn == window, pan 0; `picture_box` returns the whole band
    // (0,0,1000,800).
    let window = (0, 0, 1000, 800);
    let filling = PinZoom::filling(window);
    assert_eq!(filling.picture_box((1000, 800)), (0, 0, 1000, 800));

    // `still` drawn 2000x1600 pan (0,0) about centre (500,400): half the overhang per side ->
    // (-500,-400,1500,1200).
    let inside = PinZoom::still((2000.0, 1600.0), (0.0, 0.0), centred_on(window));
    assert_eq!(inside.picture_box((1000, 800)), (-500, -400, 1500, 1200));

    // PAN sign: positive pan.x moves the box right and exposes the picture's left side; positive pan.y
    // moves the box down and exposes its top side. pan (120,-60) -> (-380,-460,1620,1140): +120 right,
    // -60 up from (-500,-400).
    let carried = PinZoom::still((2000.0, 1600.0), (120.0, -60.0), centred_on(window));
    assert_eq!(carried.picture_box((1000, 800)), (-380, -460, 1620, 1140));

    // CONTRACT: `picture_box` fills whenever `fills(drawn, bounce, size)` holds (drawn_pixels <= size+1
    // per axis); drawn 1000x800 ignores stale pan (400,400) and returns (0,0,1000,800).
    let back = PinZoom::still((1000.0, 800.0), (400.0, 400.0), centred_on(window));
    assert_eq!(back.picture_box((1000, 800)), (0, 0, 1000, 800));
}

/// Under the cap on every frame, `picture_box` and `picture_place` must return the whole window band,
/// never the carried-picture road.
///
/// GOTCHA: `pin_zoom_to` quantises the ideal rect once per edge (`ceil(v - 0.5)` / `floor(v + 0.5)`),
/// so the placed box can be 1 px narrower than `drawn_pixels(drawn)` (`round().max(1)`); the `+1`
/// tolerance in `fills` absorbs that. Without one shared predicate, frames whose rounded ideal width
/// fell in the wrong fraction of a pixel took the carried road instead of the band-scaled road.
#[test]
fn a_picture_under_the_cap_is_the_whole_band_of_its_window_on_every_frame() {
    // Two shapes and both centre parities: 4:3 — 400x300 centre (500,400) whole, 401x301 centre
    // (500.5,400.5) half; 16:9 — 320x180 centre (460,340) whole, 400x225 centre (500,362.5) half.
    for content in [
        (300, 250, 700, 550),
        (300, 250, 701, 551),
        (300, 250, 620, 430),
        (300, 250, 700, 475),
    ] {
        let asking = PinZoomInputs {
            content,
            zoom: PinZoom::filling(content),
            dpi: DESK,
            room: bounds(),
            pointer: None,
        };
        let cap = pin_zoom_cap(&asking);
        let (start, _) = region_size(content);
        let mut drawn = start as f32;
        let mut narrowed = 0;

        // Travel below the cap in 0.05 px steps of drawn width (`pin_zoom_to` directly): sweeps every
        // sub-pixel fraction of the ideal width; every frame asserts `picture_box` and `picture_place` equal
        // the whole band (0,0,width,height).
        while drawn < cap * 0.95 {
            let plan = pin_zoom_to(&asking, drawn, &display());
            let (width, height) = region_size(plan.content);
            let (drawn_width, drawn_height) = plan.zoom.drawn_size();

            assert_eq!(
                plan.zoom.picture_box((width, height)),
                (0, 0, width, height),
                "frame {drawn} of a {cap} cap: a picture the wheel has not taken past its window is \
                 the band of it — {width} by {height} holding {:?} — and this one took the carried road",
                plan.zoom.drawn
            );
            assert_eq!(
                plan.zoom.picture_place((width, height)),
                (0.0, 0.0, width as f32, height as f32),
                "frame {drawn}: the place the sampler is handed is the same band — {:?} in {width} \
                 by {height} — and this one took the carried road",
                plan.zoom.picture_place((width, height))
            );

            // Coverage guard: at least one frame must have `drawn_pixels` one px wider than the placed box
            // (`narrowed > 0`), or the walk never crossed the pixel the two roads disagreed on.
            if drawn_width > width || drawn_height > height {
                narrowed += 1;
            }

            drawn += 0.05;
        }

        assert!(
            narrowed > 0,
            "the walk crosses the pixel the box's outward rounding takes away: {content:?}"
        );
    }
}

#[test]
fn a_frame_the_paint_fills_is_not_a_frame_the_pan_gate_carries() {
    // At cap (window (0,25,1000,775) = 1000x750, still drawn 1000x750 at centre (500,400)) with pointer
    // (700,500): drawn sweeps 1000..1010 in 0.05 px steps (`pin_zoom_to` directly). Whenever
    // `picture_box` returns the whole band, pan must be (0,0); some frames must take the carried road
    // (`overhanging > 0`).
    //
    // GOTCHA: the pan gate in `pin_zoom_to` must ask the same `fills` predicate as `picture_box` /
    // `picture_place` (drawn_pixels <= size + 1). Asking `drawn_pixels > size` without the +1 let a pan
    // through on frames the paint drew as the whole band; that pan sat in state and landed as a jump on
    // the first truly overhanging frame.
    let window = (0, 25, 1000, 775);
    let mut content = window;
    let mut zoom = PinZoom::still((1000.0, 750.0), (0.0, 0.0), centred_on(window));
    let pointer = Some((700, 500));
    let mut overhanging = 0;

    for step in 0..=200 {
        let plan = pin_zoom_to(
            &PinZoomInputs {
                content,
                zoom,
                dpi: DESK,
                room: bounds(),
                pointer,
            },
            1000.0 + step as f32 * 0.05,
            &display(),
        );

        let (width, height) = region_size(plan.content);
        if plan.zoom.picture_box((width, height)) == (0, 0, width, height) {
            assert_eq!(
                plan.zoom.pan,
                (0.0, 0.0),
                "frame {:?} put the picture on the whole band of a {width} by {height} window and \
                 carried it by the pointer as well: {:?}",
                plan.zoom.drawn,
                plan.zoom.pan
            );
        } else {
            overhanging += 1;
        }

        content = plan.content;
        zoom = plan.zoom;
    }

    assert!(
        overhanging > 0,
        "the walk goes on past the pixel of tolerance into the carried road"
    );
}

#[test]
fn a_box_laid_out_again_puts_a_zoomed_picture_back_to_filling_it() {
    // CONTRACT: `reset_pin_zoom` resets a zoomable pin to `PinZoom::filling(content)` and leaves
    // `zoom: None` untouched. Callers: every whole-window box road in
    // `src/ui/preview_window/pin_geometry.rs` (`replace_pinned_window`, `toggle_pin_maximized`,
    // `reset_pinned_size`, `apply_pin_drag` Resize, `centre_pinned_window`,
    // `carry_pinned_window_to_the_display_beside_with`).
    let mut pin = PinnedPreview {
        content: (100, 100, 500, 400),
        zoom: Some(PinZoom::still(
            (1600.0, 1200.0),
            (200.0, -100.0),
            centred_on((100, 100, 500, 400)),
        )),
        ..PinnedPreview::for_test()
    };

    reset_pin_zoom(&mut pin);
    assert_eq!(pin.zoom, Some(PinZoom::filling((100, 100, 500, 400))));

    let mut video = PinnedPreview {
        zoom: None,
        ..PinnedPreview::for_test()
    };
    reset_pin_zoom(&mut video);
    assert_eq!(video.zoom, None);
}

#[test]
fn the_wheel_is_handed_the_box_of_a_pinned_picture_and_of_nothing_else() {
    // Serialized: hold `the_room_to_itself` (`src/ui/preview_window/tests.rs`), which wraps
    // `PIN_TESTS_ONE_AT_A_TIME` (`src/ui/preview_window/pin_window.rs`); the pin slot and published
    // regions are process-wide.
    let _room = the_room_to_itself();

    // What the hook reads via `pin_zoom_keep_alive_try` (lock-free `pin_state_try` + `pin_zoom_view`):
    // `Some(window_box)` only for an uncollapsed, non-dragging zoomable picture pin; collapsed bubble,
    // `zoom: None` (video/engine/card/...) and dragging all answer `None`.
    let stood = |pin: PinnedPreview| {
        stand_pin(Some(pin));
        pin_zoom_keep_alive_try()
    };

    let picture = PinnedPreview {
        content: (100, 100, 500, 400),
        ..PinnedPreview::for_test()
    };
    assert_eq!(stood(picture), Some((100, 100, 500, 400)));

    assert_eq!(
        stood(PinnedPreview {
            collapsed: true,
            ..PinnedPreview::for_test()
        }),
        None,
        "a bubble has no window of its own"
    );

    assert_eq!(
        stood(PinnedPreview {
            zoom: None,
            ..PinnedPreview::for_test()
        }),
        None,
        "a kind the wheel does not zoom is not a box to point at"
    );

    stand_pin(None);
    assert_eq!(pin_zoom_keep_alive_try(), None, "and no pin is no box");
}

#[test]
fn a_wheel_that_asks_for_more_notches_than_any_hand_can_turn_is_answered_with_a_size_that_holds() {
    // CONTRACT: huge notch counts (`i32::MAX as f32` -> +inf step, `i32::MIN as f32` -> 0 step) must
    // still land on finite sizes: `pin_zoom_toward` clamps to `PIN_ZOOM_CEILING` (1e9 px) and
    // `pin_zoom_floor` (1% of room), so `picture_box` stays an i32 rect (right < i32::MAX) and zoom out
    // stops at the floor.
    let window = (0, 0, 1000, 800);
    let huge = zoomed(
        window,
        PinZoom::filling(window),
        i32::MAX as f32,
        Some((500, 400)),
    );
    assert_eq!(huge.zoom.drawn.0, PIN_ZOOM_CEILING);
    assert!(
        huge.zoom.picture_box((1000, 800)).2 < i32::MAX,
        "and the box it lands in is a rectangle with room either side of it"
    );

    let tiny = zoomed(window, PinZoom::filling(window), i32::MIN as f32, None);
    let (width, height) = region_size(tiny.content);
    assert!(
        width >= 10 && height >= 8,
        "a notch out that no hand can turn stops at the floor rather than going past it: {width} by {height}"
    );
}

#[test]
fn a_wheel_notch_over_a_pin_belongs_to_the_pin_while_the_pointer_is_on_it() {
    // Serialized by `the_room_to_itself()`; the pin stood up here is what `pin_zoom_keep_alive_try`
    // reads (the window box is process-wide).
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    stand_pin(Some(overlay_pin(content, PinChrome::always())));

    // Ownership rules in `src/shell/wheel_input.rs::preview_takes_the_wheel` = `pin_owns_foreground`
    // (owner == 0 hover, topmost, or `pin_owns_caret(owner, video, foreground)`) ||
    // `the_pointer_is_on(block)` (`PREVIEW_UNDER_POINTER`). Here publish the current foreground window
    // as the pin's owner; if `GetForegroundWindow()` is null, skip the body and restore. XREF:
    // `src/shell/key_input.rs::pin_owns_caret` (covered by `key_input` tests).
    let foreground = unsafe { GetForegroundWindow() };
    if foreground.0.is_null() {
        stand_pin(None);
        stand_pin(previous);
        return;
    }
    crate::app::seam::publish_pin_key_owner(foreground.0 as u64, 0);
    // Publish the pin box the hook checks (`PIN_ZOOM_REGION` = `pin_zoom_keep_alive_try()`): the hook
    // may not lock `PIN_STATE`.
    crate::app::seam::PIN_ZOOM_REGION.publish(pin_model::pin_zoom_keep_alive_try());

    // Clear the process-global count and wake event so the reads below belong to this notch only.
    crate::app::seam::publish_preview_under_the_pointer(false);
    let _ = crate::app::seam::take_pin_zoom_delta();
    unsafe {
        let _ = ResetEvent(preview_channel_event());
    }

    // System-shaped wheel message: `MSLLHOOKSTRUCT.pt` inside the pin box, delta `WHEEL_DELTA << 16` in
    // the `mouseData` high word, `HC_ACTION`, `WM_MOUSEWHEEL`.
    let info = MSLLHOOKSTRUCT {
        pt: POINT {
            x: content.0 + 10,
            y: content.1 + 10,
        },
        mouseData: (WHEEL_DELTA as u32) << 16,
        flags: 0,
        time: 0,
        dwExtraInfo: 0,
    };

    unsafe {
        let _ = crate::shell::wheel_input::wheel_hook_proc(
            HC_ACTION as i32,
            WPARAM(WM_MOUSEWHEEL as usize),
            LPARAM(&info as *const MSLLHOOKSTRUCT as isize),
        );
    }

    assert_eq!(
        crate::app::seam::take_pin_zoom_delta(),
        WHEEL_DELTA,
        "a notch over a pinned picture is the pin's and not Explorer's"
    );

    // CONTRACT: counting the notch calls `wake_preview_loop` -> `SetEvent(preview_channel_event())`;
    // without it the loop would read `PIN_ZOOM_DELTA` only at the end of its wait and zoom would start
    // unevenly.
    unsafe {
        assert_eq!(
            WaitForSingleObject(preview_channel_event(), 0),
            WAIT_OBJECT_0,
            "and the wait that would have read it is ended by the notch itself"
        );
    }

    // Owner no longer foreground (pin behind another app, `Pin Mode -> Always on Top` off) and pointer
    // not on the preview: `preview_takes_the_wheel` false -> delta stays 0, hook result != `LRESULT(1)`
    // (notch passed on so the front app scrolls), wake event not signaled.
    let _ = crate::app::seam::take_pin_zoom_delta();
    unsafe {
        let _ = ResetEvent(preview_channel_event());
    }
    crate::app::seam::publish_pin_key_owner((foreground.0 as u64) ^ 0x1000, 0);

    let handed_on = unsafe {
        crate::shell::wheel_input::wheel_hook_proc(
            HC_ACTION as i32,
            WPARAM(WM_MOUSEWHEEL as usize),
            LPARAM(&info as *const MSLLHOOKSTRUCT as isize),
        )
    };

    assert_eq!(
        crate::app::seam::take_pin_zoom_delta(),
        0,
        "a pin the user is not in does not take the wheel from the program they are working in"
    );
    assert_ne!(
        handed_on,
        LRESULT(1),
        "and the notch is handed on rather than swallowed, so that program scrolls"
    );
    unsafe {
        assert_ne!(
            WaitForSingleObject(preview_channel_event(), 0),
            WAIT_OBJECT_0,
            "and the loop that would zoom the pin is not woken for a notch that is not its own"
        );
    }

    // `Pin Mode -> Always on Top` (`publish_pin_always_on_top(true)` -> `the_pin_stands_over_everything`)
    // makes the pin own the notch regardless of foreground: delta == `WHEEL_DELTA`, hook returns
    // `LRESULT(1)`.
    let _ = crate::app::seam::take_pin_zoom_delta();
    unsafe {
        let _ = ResetEvent(preview_channel_event());
    }
    crate::app::seam::publish_pin_always_on_top(true);

    let swallowed = unsafe {
        crate::shell::wheel_input::wheel_hook_proc(
            HC_ACTION as i32,
            WPARAM(WM_MOUSEWHEEL as usize),
            LPARAM(&info as *const MSLLHOOKSTRUCT as isize),
        )
    };

    assert_eq!(
        crate::app::seam::take_pin_zoom_delta(),
        WHEEL_DELTA,
        "a pin that is always on top is the window the pointer is in"
    );
    assert_eq!(
        swallowed,
        LRESULT(1),
        "and the notch is the pin's rather than what stands behind it"
    );
    crate::app::seam::publish_pin_always_on_top(false);

    // Pointer-on-surface rule: `publish_preview_under_the_pointer(true)` (`PREVIEW_UNDER_POINTER`,
    // published once a tick by `publish_current_preview_hover`) lets a raised non-topmost pin take the
    // wheel while the keyboard stays in the listing; hook returns `LRESULT(1)` and counts `WHEEL_DELTA`.
    crate::app::seam::publish_preview_under_the_pointer(true);
    let _ = crate::app::seam::take_pin_zoom_delta();
    unsafe {
        let _ = ResetEvent(preview_channel_event());
    }

    let swallowed = unsafe {
        crate::shell::wheel_input::wheel_hook_proc(
            HC_ACTION as i32,
            WPARAM(WM_MOUSEWHEEL as usize),
            LPARAM(&info as *const MSLLHOOKSTRUCT as isize),
        )
    };

    assert_eq!(
        crate::app::seam::take_pin_zoom_delta(),
        WHEEL_DELTA,
        "a pin the pointer is on is scrolled without the click that used to be needed to reach it"
    );
    assert_eq!(
        swallowed,
        LRESULT(1),
        "and the notch is not left for the listing to scroll behind the pin"
    );
    crate::app::seam::publish_preview_under_the_pointer(false);
    crate::app::seam::PIN_ZOOM_REGION.publish(None);
    stand_pin(None);
    stand_pin(previous);
    crate::app::seam::publish_pin_key_owner(0, 0);
}

/// Fractional wheel deltas accumulate by unit: `pin_zoom_toward` uses `notch_step` with
/// `powi(trunc) * powf(frac)`, so a 40/120-notch wheel keeps all three thirds instead of rounding
/// each message to a whole notch.
///
/// INVARIANT: accumulation is on `zoom.toward` (the wheel's ask), not `drawn`, so three thirds land
/// on the same target as one whole notch.
#[test]
fn a_wheel_that_reports_less_than_a_notch_at_a_time_is_counted_by_the_unit() {
    let window = (0, 0, 1000, 800);
    let settled = PinZoom::filling(window);
    let asked = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: None,
    };

    // 40 units per message against `WHEEL_DELTA` = 120, sent as three messages.
    let mut zoom = settled;
    for _ in 0..3 {
        zoom.toward = pin_zoom_toward(&asked(zoom), 40.0 / 120.0);
    }

    assert!(
        (zoom.toward - pin_zoom_toward(&asked(settled), 1.0)).abs() < 0.01,
        "three thirds of a notch are a notch: {} of {}",
        zoom.toward,
        pin_zoom_toward(&asked(settled), 1.0)
    );
    assert!(
        zoom.toward > settled.toward * 1.05,
        "and none of the three was thrown away: {} of {}",
        zoom.toward,
        settled.toward
    );
}

/// A mid-travel notch counts from the wheel's target (`zoom.toward`), not the passing `drawn`: fast
/// and slow wheels land on the same size, and notch in + notch out cancel regardless of timing.
#[test]
fn a_notch_taken_mid_travel_is_counted_from_the_size_the_wheel_asked_for() {
    let window = (0, 0, 1000, 800);
    let settled = PinZoom::filling(window);
    let asked = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: None,
    };

    let first = pin_zoom_toward(&asked(settled), 1.0);

    // State a second notch arrives in: drawn 5% toward `first`, toward still `first` (1100).
    let mut mid = settled;
    mid.drawn = (settled.drawn.0 * 1.05, settled.drawn.1 * 1.05);
    mid.toward = first;

    let second = pin_zoom_toward(&asked(mid), 1.0);
    assert!(
        (second - first * PIN_ZOOM_PER_NOTCH).abs() < 0.01,
        "the second notch is counted from what the first one asked for: {second} against {first}"
    );
    assert!(
        (second - mid.drawn.0 * PIN_ZOOM_PER_NOTCH).abs() > 1.0,
        "and not from where the picture has got to"
    );

    // Two separate notches == one 2.0-notch step: 1100*1.1 == 1000*1.1^2 within 0.01.
    assert!(
        (second - pin_zoom_toward(&asked(settled), 2.0)).abs() < 0.01,
        "two notches are the same size whether they were taken apart or together"
    );
}

/// The wheel's ask is released over following frames (`pin_zoom_release`), not landed at once.
///
/// CONTRACT: monotonic toward the ask and never past it; 90% of the ask within
/// `PIN_ZOOM_RELEASE_SECONDS` (0.1 s); frame-rate independent (two 8 ms frames == one 16 ms frame,
/// within 0.001); snaps to `toward` within `PIN_ZOOM_SETTLED_PIXELS` (0.25 px).
#[test]
fn a_wheels_ask_is_released_over_the_frames_that_follow_it() {
    let (from, toward) = (1000.0f32, 1100.0f32);
    let of_the_ask = |released: f32| (released - from) / (toward - from);

    // 14 x 7 ms = 98 ms is under 0.1 s (< 90% released); the 15th frame crosses it (>= 90%).
    let mut released = from;
    for _ in 0..14 {
        released = pin_zoom_release(released, toward, 0.007);
        assert!(
            released >= from && released <= toward,
            "a release may only travel the way it was asked to: {released}"
        );
    }
    assert!(
        of_the_ask(released) < 0.9,
        "a tenth of a second is where nine tenths of the ask lands, and this is not there yet: {}",
        of_the_ask(released)
    );

    released = pin_zoom_release(released, toward, 0.007);
    assert!(
        of_the_ask(released) >= 0.9,
        "and the frame past it is: {}",
        of_the_ask(released)
    );

    // Frame-rate independence: two 8 ms releases == one 16 ms release within 0.001.
    let once = pin_zoom_release(from, toward, 0.016);
    let twice = pin_zoom_release(pin_zoom_release(from, toward, 0.008), toward, 0.008);
    assert!(
        (once - twice).abs() < 0.001,
        "a machine that takes its frames twice as often takes the same release: {once} against {twice}"
    );

    // A travel takes several frames at 0.016 s (frames > 3, < 120) and ends when drawn reaches toward.
    let mut frames = 0;
    let mut released = from;
    while released != toward {
        released = pin_zoom_release(released, toward, 0.016);
        frames += 1;
        assert!(
            frames < 120,
            "a travel of two seconds is not a travel: {released}"
        );
    }
    assert!(
        frames > 3,
        "a step is a travel of some frames and not a jump: {frames}"
    );

    // Arrival snap: |toward - drawn| < `PIN_ZOOM_SETTLED_PIXELS` (0.25 px) returns `toward`; test asks
    // `toward - 0.1` -> exactly `toward` (loop need not keep frame cadence for sub-pixel movement).
    assert_eq!(pin_zoom_release(toward - 0.1, toward, 0.007), toward);
}

#[test]
fn an_image_is_brought_home_by_the_zoom_out_that_reaches_the_fit() {
    // Zoom out from carried still((1500,1200), pan (700,0)) in window (0,0,1000,800) (box
    // (450,-200,1950,1000); default black `zoom_background` shows at left). Each notch is walked to its
    // end; tracks the last frame with `drawn_pixels > placed box` (may still be a `fills` frame within
    // the +1 px tolerance). That frame must cover the window (left<=0, top<=0, right>=w, bottom>=h) and
    // have |pan| < 1 px: `home_share` gives the carried pan up over the last notch of overhang, so the
    // fit is not reached by dropping the whole pan in one frame.
    let window = (0, 0, 1000, 800);
    let carried = PinZoom::still((1500.0, 1200.0), (700.0, 0.0), centred_on(window));
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((200, 400)),
    };

    // Outer loop: one notch out at a time, `toward = drawn.0 / PIN_ZOOM_PER_NOTCH`; inner loop steps
    // `pin_zoom_step` to settlement (drawn.0 == toward). Tracks `last_overhang` when drawn_pixels exceed
    // the placed box; asserts drawn strictly decreases each frame.
    let mut content = window;
    let mut zoom = carried;
    let mut last_overhang = None;
    let mut notches = 0;

    while region_size(content).0 >= 1000 && notches < 20 {
        zoom.toward = zoom.drawn.0 / PIN_ZOOM_PER_NOTCH;
        let mut frames = 0;

        while zoom.drawn.0 != zoom.toward {
            let plan = pin_zoom_step(&asking(zoom), 0.016, &display())
                .expect("a picture on its way to a size is a frame to take");
            let was = zoom.drawn.0;

            let (drawn_width, drawn_height) = plan.zoom.drawn_size();
            let (window_width, window_height) = region_size(plan.content);

            // GOTCHA: `picture_box` still returns the whole band while `fills` holds (drawn_pixels <= window+1),
            // so the tracked last frame can be a fills frame; the final assertions hold either way.
            if drawn_width > window_width || drawn_height > window_height {
                last_overhang = Some((plan.content, plan.zoom));
            }

            zoom = plan.zoom;
            content = plan.content;
            frames += 1;
            assert!(frames < 240, "a travel is not forever");
            assert!(
                zoom.drawn.0 < was,
                "the wheel was turned out and the picture comes down: {} of {was}",
                zoom.drawn.0
            );
        }

        notches += 1;
    }

    // First box once drawn is under the cap: 1500 / 1.1^5 = 931.4 ideal width, placed outward -> 932 px
    // wide (`region_size(content).0 == 932`).
    assert_eq!(
        region_size(content).0,
        932,
        "the wheel has taken the picture under the fit"
    );

    let (content, zoom) = last_overhang.expect("the wheel was turned at least once");
    let (width, height) = region_size(content);
    let (left, top, right, bottom) = zoom.picture_box((width, height));

    assert!(
        left <= 0 && top <= 0 && right >= width && bottom >= height,
        "the last frame the picture overhangs its window is already where the fit would put it, with no \
         backdrop left showing: {left}..{right} of {width} against a picture {:?} and an offset {:?}",
        zoom.drawn,
        zoom.pan
    );
    assert!(
        zoom.pan.0.abs() < 1.0 && zoom.pan.1.abs() < 1.0,
        "which is the offset a hand left given up by then, and not dropped at the fit: {:?} of 700",
        zoom.pan
    );
}

static PIN_ZOOM_TEST_MUTEX: Mutex<()> = Mutex::new(());

#[test]
fn the_image_swings_past_its_place_and_comes_back() {
    let _guard = PIN_ZOOM_TEST_MUTEX.lock().unwrap();
    // Bounce: release walks drawn 1100 -> 1000 (toward) while `pin_zoom_bounce` swings the image's pan
    // only (`bounce_swing` scales `swung_pan`; the window box stays the wheel's via `pin_zoom_to`). Test
    // enables phase 2 with `pin_zoom_bounce_speed_ms = 20` (default 0 disables it; gate default true,
    // power default 0.04, bounce_ms default 100) and restores `DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS`.
    let window = (0, 0, 1000, 800);
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((200, 400)),
    };
    let mut zoom = PinZoom::still((1100.0, 880.0), (451.0, 0.0), centred_on(window));
    zoom.toward = 1000.0;

    // `home` = left edge of the fit-centred picture at current drawn: (1000 - drawn.0)/2; `past` > 0 only
    // during phase-2 overshoot (swung pan negative). Resting check: |home - picture_box.left| < 2.
    let home = |zoom: &PinZoom| (1000.0 - zoom.drawn.0) / 2.0;
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_speed_ms = 20;
    }

    let mut swang = 0.0f32;
    let mut frames = 0;

    while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
        zoom = plan.zoom;
        let (left, _, _, _) = zoom.picture_box((1000, 800));
        let past = home(&zoom) - left as f32;
        swang = swang.max(past);
        frames += 1;
        assert!(frames < 240, "a travel and its bounce are not forever");
    }

    assert!(
        swang > 8.0,
        "the image is swung past its place by more than a hair: {swang} pixels"
    );
    assert!(
        swang < 100.0,
        "and never far off its window: {swang} pixels past the middle"
    );
    assert!(
        zoom.bounce == 0.0,
        "and the swing is over with, leaving nothing to undo"
    );
    assert!(
        (home(&zoom) - zoom.picture_box((1000, 800)).0 as f32).abs() < 2.0,
        "so it comes to rest in the place the fit would put it"
    );

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_speed_ms = crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS;
    }
}

/// Zoom out to a still-oversized target (1200 -> 1090.9 > cap 1000) never starts a bounce (the
/// `toward > cap` guard in `pin_zoom_bounce`) and keeps pan > 200 (`home_share` trims only within the
/// last notch of overhang, drawn < 1100).
///
/// CONTRACT: zoom out from 1090.9 to 991.7 (< cap) clamps `toward` exactly to the cap 1000.0
/// (`pin_zoom_toward`), then the travel to the fit bounces with phase 2 (speed set to 20 ms) and
/// ends at pan (0,0), bounce 0, box (0,0,1000,800).
#[test]
fn intermediate_zoom_out_does_not_bounce_and_zoom_out_to_fit_clamps_and_bounces_cleanly() {
    let _guard = PIN_ZOOM_TEST_MUTEX.lock().unwrap();
    let window = (0, 0, 1000, 800);
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((200, 400)),
    };

    // still 1200x960 (> cap 1000), pan (300,50), centre (500,400).
    let mut zoom = PinZoom::still((1200.0, 960.0), (300.0, 50.0), centred_on(window));

    // Notch out: toward = 1200 / 1.1 = 1090.9 > cap 1000.
    let next_toward = pin_zoom_toward(&asking(zoom), -1.0);
    assert!(
        next_toward > 1000.0,
        "the first notch out leaves the image still oversized: {next_toward}"
    );
    zoom.toward = next_toward;

    // Walk the travel to 1090.9; bounce must stay 0 on every frame.
    while zoom.drawn.0 != zoom.toward {
        let plan = pin_zoom_step(&asking(zoom), 0.016, &display()).expect("frame in flight");
        zoom = plan.zoom;
        assert_eq!(
            zoom.bounce, 0.0,
            "intermediate zoom out to oversized never starts a bounce"
        );
    }
    // Pan stays > 200: `home_share` only trims over the last notch of overhang (drawn < 1100), not to zero.
    assert!(
        zoom.pan.0 > 200.0,
        "pan is not prematurely reduced by home_share while still oversized: {}",
        zoom.pan.0
    );

    // Next notch out: 1090.9 / 1.1 = 991.7 < cap -> `pin_zoom_toward` clamps exactly to 1000.0.
    let fit_toward = pin_zoom_toward(&asking(zoom), -1.0);
    assert_eq!(
        fit_toward, 1000.0,
        "a zoom out crossing the fit boundary clamps to fit (1000.0) first"
    );
    zoom.toward = fit_toward;

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_speed_ms = 20;
    }

    let mut swang = 0.0f32;
    let mut saw_bounce = false;
    let mut frames = 0;

    while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
        zoom = plan.zoom;
        if zoom.bounce > 0.0 {
            saw_bounce = true;
        }
        let (left, _, _, _) = zoom.picture_box((1000, 800));
        let past = 0.0 - left as f32;
        swang = swang.max(past);
        frames += 1;
        assert!(frames < 240, "a travel and its bounce are not forever");
    }

    assert!(
        saw_bounce,
        "the bounce triggered when heading home to the fit"
    );
    assert!(swang > 4.0, "the bounce swung past center: {swang} pixels");
    assert_eq!(zoom.bounce, 0.0, "bounce finished");
    assert_eq!(zoom.pan, (0.0, 0.0), "pan came home completely to zero");
    assert_eq!(
        zoom.picture_box((1000, 800)),
        (0, 0, 1000, 800),
        "the image settled cleanly at fit to screen without bouncing back"
    );

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_speed_ms = crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS;
    }
}

#[test]
fn pin_zoom_bounce_duration_respects_config() {
    let _guard = PIN_ZOOM_TEST_MUTEX.lock().unwrap();
    let window = (0, 0, 1000, 800);
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((200, 400)),
    };

    // `pin_zoom_bounce_ms = 0` disables bounce (`pin_zoom_bounce` returns 0 when move duration <= 0).
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_ms = 0;
    }
    let mut zoom = PinZoom::still((1100.0, 880.0), (451.0, 0.0), centred_on(window));
    zoom.toward = 1000.0;
    while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
        zoom = plan.zoom;
        assert_eq!(zoom.bounce, 0.0, "0 ms config disables bounce");
    }

    // Restore `DEFAULT_PIN_ZOOM_BOUNCE_MS`.
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_ms = crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_MS;
    }
}

/// `pin_zoom_bounce_gate = false` skips phase-2 overshoot; the phase-1 glide still returns the image
/// smoothly to centre (swang < 1.0, final pan (0,0), box (0,0,1000,800)).
///
/// GOTCHA: `pin_zoom_bounce_speed_ms` default 0 already disables phase 2; this test leaves speed at
/// default and only flips the gate.
#[test]
fn pin_zoom_bounce_gate_disabled_skips_overshoot() {
    let _guard = PIN_ZOOM_TEST_MUTEX.lock().unwrap();
    let window = (0, 0, 1000, 800);
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((200, 400)),
    };

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_gate = false;
    }

    let mut zoom = PinZoom::still((1100.0, 880.0), (451.0, 0.0), centred_on(window));
    zoom.toward = 1000.0;
    let home = |zoom: &PinZoom| (1000.0 - zoom.drawn.0) / 2.0;
    let mut swang = 0.0f32;

    while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
        zoom = plan.zoom;
        let (left, _, _, _) = zoom.picture_box((1000, 800));
        let past = home(&zoom) - left as f32;
        swang = swang.max(past);
    }

    // Gate off -> no swing past centre (swang < 1.0); phase 2 is also off at default speed_ms 0.
    assert!(
        swang < 1.0,
        "when gate is disabled, image never swings past center: swang={swang}"
    );
    assert_eq!(zoom.pan, (0.0, 0.0));
    assert_eq!(zoom.picture_box((1000, 800)), (0, 0, 1000, 800));

    // Restore `DEFAULT_PIN_ZOOM_BOUNCE_GATE`.
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_gate = crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_GATE;
    }
}

/// Sets `pin_zoom_bounce_gate = true`, `pin_zoom_bounce_speed_ms = 40`, `pin_zoom_bounce_power = 0.08`
/// (phase 2 on); asserts overshoot > 20 px and final pan (0,0); restores all three defaults.
#[test]
fn pin_zoom_bounce_speed_and_power_configurable() {
    let _guard = PIN_ZOOM_TEST_MUTEX.lock().unwrap();
    let window = (0, 0, 1000, 800);
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((200, 400)),
    };

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_gate = true;
        config.pin_zoom_bounce_speed_ms = 40;
        config.pin_zoom_bounce_power = 0.08;
    }

    let mut zoom = PinZoom::still((1100.0, 880.0), (451.0, 0.0), centred_on(window));
    zoom.toward = 1000.0;
    let home = |zoom: &PinZoom| (1000.0 - zoom.drawn.0) / 2.0;
    let mut swang = 0.0f32;

    while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
        zoom = plan.zoom;
        let (left, _, _, _) = zoom.picture_box((1000, 800));
        let past = home(&zoom) - left as f32;
        swang = swang.max(past);
    }

    // power 0.08 on pan 451 -> peak swung pan -451 * 0.08 = ~-36 px (assert swang > 20).
    assert!(
        swang > 20.0,
        "higher power yields proportionally larger overshoot: swang={swang}"
    );
    assert_eq!(zoom.pan, (0.0, 0.0));

    // Restore `DEFAULT_PIN_ZOOM_BOUNCE_GATE`, `DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS`, `DEFAULT_PIN_ZOOM_BOUNCE_POWER`.
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.pin_zoom_bounce_gate = crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_GATE;
        config.pin_zoom_bounce_speed_ms = crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS;
        config.pin_zoom_bounce_power = crate::config::config::DEFAULT_PIN_ZOOM_BOUNCE_POWER;
    }
}

#[test]
fn a_picture_sitting_in_the_middle_neither_bounces_nor_keeps_the_loop_awake() {
    // Bounce needs a non-zero pan to swing: a centred picture (pan (0,0)) fails `pin_zoom_bounce`'s
    // `swung = max(|pan|) * (1 + power) > PIN_ZOOM_BOUNCE_LEAST_PIXELS` gate. Zoom out from still
    // 1200x960 pan (0,0) to the fit asserts bounce == 0 and pan == (0,0) every frame; the loop ends when
    // travelling is false (no extra frame cadence for a bounce).
    let window = (0, 0, 1000, 800);
    // still 1200x960 pan (0,0) centred (500,400): overhangs the 1000x800 window with no offset.
    let mut zoom = PinZoom::still((1200.0, 960.0), (0.0, 0.0), centred_on(window));
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((500, 400)),
    };

    assert!(
        zoom.drawn.0 > 1000.0 && zoom.pan == (0.0, 0.0),
        "the picture overhangs its window and sits in the middle of it"
    );
    let mut frames = 0;

    while zoom.drawn.0 > 1000.0 {
        zoom.toward = zoom.drawn.0 / PIN_ZOOM_PER_NOTCH;

        while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
            zoom = plan.zoom;
            frames += 1;
            assert_eq!(
                zoom.bounce, 0.0,
                "frame {frames} swings an image that has nothing to bring home"
            );
            assert_eq!(zoom.pan, (0.0, 0.0), "and gives up an offset it never had");
            assert!(frames < 240, "a travel is not forever");
        }
    }

    assert!(frames > 1, "the wheel was turned at least once");
}

#[test]
fn a_zoom_in_gives_up_nothing_of_an_offset() {
    // Zoom in never applies `home_share` (`pin_zoom_to` scales pan only when drawn.0 < input drawn.0):
    // from still 1024x819.2 pan (383,0), one notch in (toward 1126.4) about pointer (500,400) keeps
    // pan.0 > 0.9 * 383 on every frame (anchor pan grows with drawn).
    let window = (0, 0, 1000, 800);
    let carried = PinZoom::still((1024.0, 819.2), (383.0, 0.0), centred_on(window));
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((500, 400)),
    };

    let mut zoom = carried;
    zoom.toward = zoom.drawn.0 * PIN_ZOOM_PER_NOTCH;
    let mut frames = 0;

    while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
        zoom = plan.zoom;
        frames += 1;
        assert!(
            zoom.pan.0 > carried.pan.0 * 0.9,
            "frame {frames} gives up an offset a zoom in has no business giving up: {}",
            zoom.pan.0
        );
        assert!(frames < 240, "a travel is not forever");
    }
}

/// One travel frame is `pin_zoom_release`, not the ask itself: a notch's tenth is carried out over
/// following frames (`pin_zoom_release`), so the picture keeps moving after the hand stops.
#[test]
fn a_frame_of_a_travel_is_the_wheels_ask_released_and_not_the_ask_itself() {
    let window = (0, 0, 1000, 800);
    let settled = PinZoom::filling(window);
    let toward = settled.drawn.0 * PIN_ZOOM_PER_NOTCH;
    let asking = |zoom| PinZoomInputs {
        content: window,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((500, 400)),
    };

    let mut travelling = settled;
    travelling.toward = toward;
    let step = pin_zoom_step(&asking(travelling), 0.007, &display())
        .expect("a picture on its way to a size is a frame to take");

    // 7 ms frame: released_share = 1 - 0.1^(0.007/0.1) = 1 - 0.1^0.07 = 0.1489 -> drawn 1000 +
    // 100*0.1489 = 1014.89 (within 0.05); `toward` stays 1100.
    assert!(
        (step.zoom.drawn.0 - 1014.89).abs() < 0.05,
        "a frame releases a seventh of what is left of the ask: {} of 1014.89",
        step.zoom.drawn.0
    );
    assert_eq!(
        step.zoom.toward, toward,
        "the ask is where the wheel put it"
    );
}

/// A travel past the cap leaves the window at the cap box and grows only the picture inside it —
/// the two stages held apart frame by frame (`pin_zoom_step`).
///
/// CONTRACT: `step.content == cap.content`; `drawn` moves toward `toward` without passing it;
/// `PinZoomInputs::pointer` (captured from `PinZoom::anchor` by `aim_pin_zoom`) anchors the picture.
/// A settled cap view has `travelling()` false, so `pin_zoom_step` returns None.
#[test]
fn a_travel_past_the_cap_leaves_the_window_where_it_is() {
    let cap = at_the_cap((500, 400));
    let stopped = cap.content;
    let toward = cap.zoom.drawn.0 * PIN_ZOOM_PER_NOTCH;
    let asking = |zoom| PinZoomInputs {
        content: stopped,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some((500, 400)),
    };

    let mut travelling = cap.zoom;
    travelling.toward = toward;
    let step = pin_zoom_step(&asking(travelling), 0.016, &display())
        .expect("a picture on its way to a size is a frame to take");

    assert_eq!(
        step.content, stopped,
        "the window has stopped and stays stopped"
    );
    assert!(
        step.zoom.drawn.0 > cap.zoom.drawn.0 && step.zoom.drawn.0 < toward,
        "and the picture is part of the way to the size it was asked for: {} of {toward}",
        step.zoom.drawn.0
    );
    assert_eq!(step.zoom.toward, toward, "aimed where the wheel asked");
    assert!(step.zoom.drawn.0 < toward, "and still moving");

    assert!(
        pin_zoom_step(&asking(cap.zoom), 0.016, &display()).is_none(),
        "a picture already at the size it was asked for has nothing to carry"
    );
}

/// Past the cap the travel keeps the picture point under `PinZoomInputs::pointer` fixed: its share
/// of the picture width under the anchor must stay within 0.005 per frame (anchor (900,700), 6
/// notches of travel at 0.016 s, drawn must exceed 1.5x).
///
/// WHY: each frame re-anchors from the previous frame's content centre + pan; any other placement
/// rule walks the anchored point a little each frame (visible sideways creep).
#[test]
fn a_travel_past_the_cap_keeps_the_point_of_the_picture_under_its_anchor() {
    // Anchor (900,700) is far off the picture middle (500,400), so a placement error moves the share; a
    // centre anchor would hide placement errors.
    let anchor = (900, 700);
    let cap = at_the_cap(anchor);
    let toward = cap.zoom.drawn.0 * PIN_ZOOM_PER_NOTCH.powi(6);
    let asking = |zoom| PinZoomInputs {
        content: cap.content,
        zoom,
        dpi: DESK,
        room: bounds(),
        pointer: Some(anchor),
    };

    // Share of picture width under the anchor: (900 - (window_centre.x + pan.round())) / drawn.0; uses
    // rounded pan, so the 0.005 tolerance absorbs integer-pixel rounding.
    let under_the_anchor = |zoom: &PinZoom| {
        let centre = (cap.content.0 + cap.content.2) / 2 + zoom.pan.0.round() as i32;

        (anchor.0 - centre) as f32 / zoom.drawn.0
    };

    let mut zoom = cap.zoom;
    zoom.toward = toward;
    let before = under_the_anchor(&zoom);
    let mut frames = 0;

    while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
        zoom = plan.zoom;
        frames += 1;
        assert!(
            (under_the_anchor(&zoom) - before).abs() < 0.005,
            "frame {frames} moved the picture under the anchor: {} against {before}",
            under_the_anchor(&zoom)
        );
        assert!(frames < 120, "a travel of two seconds is not a travel");
    }

    assert!(
        zoom.drawn.0 > cap.zoom.drawn.0 * 1.5,
        "and the picture did travel: {} of {toward}",
        zoom.drawn.0
    );
}

/// Travel frames must keep the wheel's point under the pointer in the floats the picture is drawn
/// at (`PinZoom::picture_place`), not only in whole-pixel arithmetic.
///
/// GOTCHA: `drawn` is walked by fractions of a pixel per frame; `picture_box` rounds to a whole-pixel
/// grid, so each half-pixel crossing steps the whole picture a pixel (a visible backwards jolt when
/// the frame's own travel is smaller). The sampler is handed `picture_place`'s float rect, so the
/// anchored point must stay within 0.01 px of the pointer on every frame (4 anchors, 6 notches of
/// travel at 0.016 s, drawn must exceed 1.5x).
#[test]
fn a_travel_keeps_the_point_of_the_picture_under_the_wheel_where_it_is_drawn() {
    for anchor in [(900, 700), (100, 100), (500, 400), (890, 60)] {
        let cap = at_the_cap(anchor);
        let toward = cap.zoom.drawn.0 * PIN_ZOOM_PER_NOTCH.powi(6);
        let asking = |zoom| PinZoomInputs {
            content: cap.content,
            zoom,
            dpi: DESK,
            room: bounds(),
            pointer: Some(anchor),
        };
        let (width, height) = region_size(cap.content);

        // Share of picture width under the pointer, from `picture_place` floats: share = (anchor_local.x -
        // left) / drawn_width. Anchor is converted to window-local coordinates (anchor - cap.content.0/1)
        // because `picture_place` is band-local; a whole-pixel box would consume the 0.01 px tolerance.
        let anchor = (anchor.0 - cap.content.0, anchor.1 - cap.content.1);
        let (left, _, drawn_width, _) = cap.zoom.picture_place((width, height));
        let share = (anchor.0 as f32 - left) / drawn_width;

        let mut zoom = cap.zoom;
        zoom.toward = toward;
        let mut frames = 0;

        while let Some(plan) = pin_zoom_step(&asking(zoom), 0.016, &display()) {
            zoom = plan.zoom;
            let (left, _, drawn_width, _) = zoom.picture_place((width, height));
            let drawn_at = left + share * drawn_width;

            assert!(
                (drawn_at - anchor.0 as f32).abs() <= 0.01,
                "frame {frames} drew the point of the picture the wheel read {} pixels from where the \
                 hand left it",
                drawn_at - anchor.0 as f32
            );
            frames += 1;
            assert!(frames < 120, "a travel of two seconds is not a travel");
        }

        assert!(
            zoom.drawn.0 > cap.zoom.drawn.0 * 1.5,
            "and the picture did travel: {} of {toward}",
            zoom.drawn.0
        );
    }
}

/// A wheel notch only writes the target: `aim_pin_zoom` sets `PinZoom::toward` (and `anchor`,
/// reseating `centre` when settled) under one `pin_state` lock and leaves `drawn` untouched; travel
/// frames are the loop's `pin_zoom_step` (`pin_zoom_in_flight` keeps the cadence).
///
/// The hook itself only adds the raw delta to `PIN_ZOOM_DELTA` atomically and wakes the loop
/// (`src/shell/wheel_input.rs::wheel_hook_proc`); `aim_pin_zoom` runs on the preview loop.
#[test]
fn a_notch_aims_the_picture_and_leaves_it_where_it_is() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let pin = overlay_pin(content, PinChrome::always());
    let drawn = pin.zoom.expect("a picture the wheel zooms").drawn;
    stand_pin(Some(pin));

    assert!(
        !pin_zoom_in_flight(),
        "a picture nothing has been asked of is going nowhere"
    );
    assert_eq!(
        pin_zoom_oversize_box(),
        None,
        "and a picture drawn at 100x100 in a 400x300 window overhangs neither axis (100x100 <= \
         400x300), so no frame is owed to it"
    );

    aim_pin_zoom(1.0);

    let zoom = pin_state()
        .and_then(|pinned| pinned.pin().and_then(|pin| pin.zoom))
        .expect("the pin this test stood up");
    assert_eq!(
        zoom.drawn, drawn,
        "a notch writes down where the picture is going and does not move it"
    );
    assert!(
        (zoom.toward - drawn.0 * PIN_ZOOM_PER_NOTCH).abs() < 0.01,
        "and what it wrote down is one notch further out: {} of {}",
        zoom.toward,
        drawn.0 * PIN_ZOOM_PER_NOTCH
    );
    assert!(
        pin_zoom_in_flight(),
        "so there is a travel for the loop to take"
    );

    stand_pin(None);
    stand_pin(previous);
}

/// A zoom that changes the window size is a resize and writes `PinnedPreview::bound` = longest side
/// of the new box (max 1), same rule as `apply_pin_drag` Resize; a zoom past the cap changes neither
/// window nor bound.
///
/// CONTRACT: under the cap window == picture (window grows/shrinks with drawn, bound follows);
/// past the cap `step_pin_zoom` writes no bound because `region_size(plan.content)` equals
/// `region_size(pin.content)`.
#[test]
fn a_zoom_that_sizes_the_window_leaves_its_size_as_the_bound() {
    let _room = the_room_to_itself();
    let previous = take_pin_for_a_test();

    let content = (100, 100, 500, 400);
    let mut pin = overlay_pin(content, PinChrome::always());
    pin.zoom = Some(PinZoom::filling(content));
    pin.bound = None;
    stand_pin(Some(pin));

    let settle = || {
        let mut frames = 0;
        while pin_zoom_in_flight() {
            unsafe { step_pin_zoom(0.016) };
            frames += 1;
            assert!(frames < 600, "a travel settles");
        }
    };
    let standing = || {
        pin_state()
            .and_then(|pinned| {
                pinned
                    .pin()
                    .map(|pin| (pin.content, pin.bound, pin.zoom.expect("the wheel's view")))
            })
            .expect("the pin this test stood up")
    };

    // In under the cap: one notch 400x300 -> 440x330; bound == longest side 440; drawn.0 > 430.
    aim_pin_zoom(1.0);
    settle();
    let (grown, bound, zoom) = standing();
    assert!(
        region_size(grown).0 > 400,
        "one notch in grew the window past its take-up width: {grown:?}"
    );
    assert_eq!(
        bound,
        Some(region_size(grown).0.max(region_size(grown).1)),
        "and the size it grew to is the bound: {bound:?} for {grown:?}"
    );
    assert!(
        zoom.drawn.0 > 430.0,
        "and the picture travelled with it: {}",
        zoom.drawn.0
    );

    // Out under the cap: window shrinks back; bound follows down to the longest side of the smaller box.
    aim_pin_zoom(-1.0);
    settle();
    let (shrunk, bound_after_out, _) = standing();
    assert!(
        region_size(shrunk).0 < region_size(grown).0,
        "one notch out shrank the window back: {shrunk:?}"
    );
    assert_eq!(
        bound_after_out,
        Some(region_size(shrunk).0.max(region_size(shrunk).1)),
        "and the bound followed it down: {bound_after_out:?} for {shrunk:?}"
    );

    // Past the cap (after aim 50.0): 1 more notch keeps content and bound unchanged while drawn grows.
    aim_pin_zoom(50.0);
    settle();
    let (at_cap, bound_at_cap, zoom_at_cap) = standing();
    assert!(
        zoom_at_cap.drawn.0 > region_size(at_cap).0 as f32,
        "the picture is past its window: drawn {} in {at_cap:?}",
        zoom_at_cap.drawn.0
    );
    aim_pin_zoom(1.0);
    settle();
    let (past_cap, bound_past_cap, zoom_past_cap) = standing();
    assert_eq!(
        past_cap, at_cap,
        "a notch past the cap asks for no other window"
    );
    assert_eq!(
        bound_past_cap, bound_at_cap,
        "and writes no bound: the size it stopped at stands"
    );
    assert!(
        zoom_past_cap.drawn.0 > zoom_at_cap.drawn.0,
        "while the picture itself went on growing: {} of {}",
        zoom_past_cap.drawn.0,
        zoom_at_cap.drawn.0
    );

    stand_pin(None);
    stand_pin(previous);
}

/// `MediaType::is_zoomable_picture` decides the wheel view at take-up: the five zoomable kinds this
/// test covers (`StaticImage`, `Comic`, `Calibre`, `Libre`, `Office`) come back with
/// `Some(PinZoom::filling(pin.content))`; non-picture kinds come back `zoom: None`.
///
/// Refusals covered: engine-drawn documents (`EngineSvg`/`EngineFont` own window), films
/// (`Video`/`NativeVideo` player frames), layouts/cards (`Text`, `Archive`, `Peazip`, `Audio`) and
/// `Pdf`. `Pdf` is excluded by `MediaType::is_zoomable_picture` outright: in Full Mode the band is
/// Chromium's viewer (wheel = document scroll / Ctrl-zoom), a Preview Mode PDF pin keeps only the
/// page-one raster; either way `pin.zoom` stays `None` so `PIN_ZOOM_REGION` never covers it (see
/// `src/engines/pdf_viewer.rs`, `ARCHITECTURE.md` section "The two PDF roads").
#[test]
fn a_page_is_a_picture_the_wheel_zooms_and_a_card_or_an_engines_window_is_not() {
    let _room = the_room_to_itself();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_pin = take_pin_for_a_test();

    // One road for every kind: put a media of `kind` in `CURRENT_MEDIA` and call
    // `take_up_pinned_window(path, (100,80,800,400))`; assert on the returned pin's `zoom`.
    let stood = |kind: MediaType| {
        let mut media = create_loading_media(400, 300);
        media.media_type = kind;
        if let Ok(mut current) = CURRENT_MEDIA.lock() {
            *current = Some(media);
        }
        take_up_pinned_window(&PathBuf::from("a-pinned-file"), (100, 80, 800, 400))
    };

    for kind in [
        MediaType::StaticImage,
        MediaType::Comic,
        MediaType::Calibre,
        MediaType::Libre,
        MediaType::Office,
    ] {
        let pin = stood(kind);
        assert_eq!(
            pin.zoom,
            Some(PinZoom::filling(pin.content)),
            "{kind:?} is a frame this window draws, so the wheel zooms it: the pin is taken up with \
             its picture filling the window"
        );
    }

    for kind in [
        MediaType::EngineSvg,
        MediaType::EngineFont,
        MediaType::Video,
        MediaType::NativeVideo,
        MediaType::Text,
        MediaType::Archive,
        MediaType::Peazip,
        MediaType::Audio,
        // Pdf: not in `is_zoomable_picture` (Full Mode band is Chromium's viewer; Preview Mode is a
        // page-one raster), so `pin.zoom` stays None: no app zoom view for a notch to write.
        MediaType::Pdf,
    ] {
        let pin = stood(kind);
        assert_eq!(
            pin.zoom, None,
            "{kind:?} is not a still picture this window holds, so there is no view for the wheel \
             to write"
        );
    }

    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    stand_pin(previous_pin);
}

/// A pinned text page that fits its box has no scroll, so `publish_text_wheel_boxes` publishes it as
/// `TEXT_SIZE_REGION` (`holding && pinned`, `scrollable = false`) for Ctrl+wheel size, not as
/// `TEXT_SCROLL_REGION`.
///
/// Test loads a short page (`can_scroll()` false) and calls `publish_text_wheel_boxes` directly:
/// `(Some(content), false, true, true)` -> `TEXT_SIZE_REGION` Some, `TEXT_SCROLL_REGION` None;
/// `(Some(content), false, false, true)` -> `TEXT_SIZE_REGION` None (page-less pin publishes no size
/// region).
#[test]
fn a_short_page_is_still_a_page_a_ctrl_wheel_resizes() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_regions = POINTER_HOLD_REGIONS.get();
    let previous_holding = TEXT_PREVIEW_HOLDING.swap(true, Ordering::AcqRel);

    let content = (100, 100, 500, 400);
    stand_pin(Some(overlay_pin(content, PinChrome::always())));

    // Two-line page in a 400x300 box: `load_text_preview` must report `!can_scroll()`.
    let folder = std::env::temp_dir().join("rust-hover-preview-pin-zoom");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-that-fits.txt");
    std::fs::write(
        &path,
        "one line
another
",
    )
    .expect("a written page");
    let Some(page) = load_text_preview(
        &path,
        400,
        300,
        96,
        TEST_SCREEN_HEIGHT,
        current_text_options(),
    ) else {
        panic!("a page of text was not loaded")
    };
    assert!(
        !page
            .text_state
            .as_ref()
            .map(|state| state.can_scroll())
            .unwrap_or(true),
        "the page fits the box it was loaded in, so it has no scroll of its own"
    );
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }

    // Hold region for a pin = its window box (what `publish_pointer_hold` publishes); then the wheel
    // boxes.
    POINTER_HOLD_REGIONS.publish(&[content]);

    publish_text_wheel_boxes(Some(content), false, true, true);
    assert!(
        crate::app::seam::TEXT_SIZE_REGION.get().is_some(),
        "a pin whose page fits its box publishes a region the size's own wheel reads"
    );
    assert!(
        crate::app::seam::TEXT_SCROLL_REGION.get().is_none(),
        "and the scroll's own region is not it: a page that cannot scroll has nothing to give"
    );

    // The region belongs to a page, not to any pinned pin: `holding = false` (not a page) -> None even
    // though pinned and region Some. Pinned pictures zoom through `PIN_ZOOM_REGION` on plain wheel;
    // Ctrl+wheel size is text-only (`src/shell/wheel_input.rs::wheel_hook_proc`).
    publish_text_wheel_boxes(Some(content), false, false, true);
    assert!(
        crate::app::seam::TEXT_SIZE_REGION.get().is_none(),
        "a pin that is not showing a page is not a page to resize"
    );

    crate::app::seam::TEXT_SCROLL_REGION.publish(None);
    crate::app::seam::TEXT_SIZE_REGION.publish(None);
    TEXT_PREVIEW_HOLDING.store(previous_holding, Ordering::Release);
    POINTER_HOLD_REGIONS.restore(previous_regions);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    stand_pin(previous_pin);
}

/// Off-display origin for this file's test windows: UNIT: screen px; a run of the suite creates no
/// visible window and no pointer can land in it.
const NOWHERE: i32 = -32000;

/// A pinned page takes the wheel through the pin's own window, not the hidden hover window the loop
/// hands `publish_pointer_hold`.
///
/// Regression: `publish_pointer_hold` asked visibility of its `hwnd` argument; for an own-window pin
/// (`pin_should_stand_in_its_own_window`) the hover preview is down, so every
/// `POINTER_HOLD_HEARTBEAT_MS` withdrew the hold (`TEXT_PREVIEW_SCROLLABLE`, regions,
/// `TEXT_PREVIEW_HOLDING`) and `TEXT_SCROLL_REGION` was None. Now the visibility ask uses
/// `pinned_window()` when `pinned()` (`src/ui/preview_window/pointer.rs::publish_pointer_hold`). Test
/// publishes the hidden preview + own visible pin window with a scrollable page and asserts
/// `TEXT_SCROLL_REGION == Some(box_)`.
#[test]
fn a_pinned_page_takes_the_wheel_though_the_hover_window_is_down() {
    let _room = the_room_to_itself();
    // Hold `POINTER_STAND_IN` (`src/ui/preview_window/tests.rs`): serializes tests writing process-wide
    // pointer/region state.
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    let previous_own = pin_is_its_own_window();
    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    let previous_regions = POINTER_HOLD_REGIONS.get();
    let previous_anchor = TEXT_SCROLL_ANCHOR
        .lock()
        .ok()
        .and_then(|mut anchor| anchor.take());
    let previous_holding = TEXT_PREVIEW_HOLDING.swap(false, Ordering::AcqRel);
    let previous_scrollable = TEXT_PREVIEW_SCROLLABLE.swap(false, Ordering::AcqRel);

    // Own-window pin at box_ (100,100,500,700), shown without activation: where a user's own-window pin
    // stands.
    let box_ = (100, 100, 500, 700);
    stand_pin(Some(overlay_pin(box_, PinChrome::always())));
    pin_stands_in_its_own_window(true);
    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd =
        unsafe { pin_real_window::real_pin_window_at(box_) }.expect("the pin's own window");
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }

    // Hidden hover window (never shown): the handle a loop tick keeps in `PREVIEW_HWND` and passes to
    // `publish_pointer_hold`.
    let preview = unsafe {
        a_window_of_the_suite_kept_back(
            WINDOW_EX_STYLE::default(),
            w!("STATIC"),
            WS_POPUP,
            (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        )
    };
    PREVIEW_HWND.store(preview.0 as isize, Ordering::SeqCst);

    // 200-line page loaded into a 400x560 box: must be scrollable (`can_scroll()` true).
    let folder = std::env::temp_dir().join("rust-hover-preview-pinned-page-wheel");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-longer-than-its-box.txt");
    let written: String = (0..200).map(|line| format!("line {line}\n")).collect();
    std::fs::write(&path, written).expect("a written page");
    let Some(page) = load_text_preview(
        &path,
        400,
        560,
        96,
        TEST_SCREEN_HEIGHT,
        current_text_options(),
    ) else {
        panic!("a page of text was not loaded")
    };
    assert!(
        page.text_state
            .as_ref()
            .map(|state| state.can_scroll())
            .unwrap_or(false),
        "the page runs past the box it was loaded in, so the wheel has somewhere to take it"
    );
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }

    assert!(
        !unsafe { IsWindowVisible(preview) }.as_bool(),
        "the hover's window is down, which is what a pin standing in its own window leaves it"
    );
    assert!(
        unsafe { IsWindowVisible(pin_hwnd) }.as_bool(),
        "and the pin's own window is the one on the screen"
    );

    // SAFETY: both handles are windows this test owns; `publish_pointer_hold` only reads their state.
    unsafe { publish_pointer_hold(preview) };

    assert_eq!(
        crate::app::seam::TEXT_SCROLL_REGION.get(),
        Some(box_),
        "the pin's own window is the box the page is drawn in, and so the box the wheel has to be \
         inside of: asked of the hover's window, which is down, the hold is withdrawn and every notch \
         over a pinned page is Explorer's"
    );

    // SAFETY: both windows are this test's own; every global written above is restored here.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        put_away_a_window_of_the_suite(preview);
        let _ = DestroyWindow(pin_hwnd);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    if let Ok(mut anchor) = TEXT_SCROLL_ANCHOR.lock() {
        *anchor = previous_anchor;
    }
    POINTER_HOLD_REGIONS.restore(previous_regions);
    TEXT_PREVIEW_HOLDING.store(previous_holding, Ordering::Release);
    TEXT_PREVIEW_SCROLLABLE.store(previous_scrollable, Ordering::Release);
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        *media = previous_media;
    }
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

/// Screen rect of `hwnd` as the desktop has it: `GetWindowRect` -> (left, top, right, bottom);
/// UNIT: screen px; failure leaves (0,0,0,0).
///
/// # Safety
///
/// `hwnd` must be a live window handle (this test's or the app's own).
unsafe fn window_rect(hwnd: HWND) -> ScreenRegion {
    let mut rect = RECT::default();
    let _ = GetWindowRect(hwnd, &mut rect);
    (rect.left, rect.top, rect.right, rect.bottom)
}

/// Test fixture: own-window picture pin at `box_` with `zoom`, plus a hidden preview window stored in
/// `PREVIEW_HWND` (the hover window a wrong road would answer from). Returns `(pin_hwnd, preview)`.
///
/// CONTRACT for callers: hold `the_room_to_itself()`; restore `PREVIEW_HWND`, the real pin window
/// (`pin_real_window::stand_real_pin_window_for_a_test`), `pin_stands_in_its_own_window`, and the pin
/// (`stand_pin`); destroy both windows.
///
/// # Safety
///
/// Both returned HWNDs belong to the caller/test and must be destroyed by it.
unsafe fn a_picture_pin_in_a_window_of_its_own(box_: ScreenRegion, zoom: PinZoom) -> (HWND, HWND) {
    let mut pin = overlay_pin(box_, PinChrome::always());
    pin.zoom = Some(zoom);
    stand_pin(Some(pin));
    pin_stands_in_its_own_window(true);

    pin_real_window::stand_real_pin_window_for_a_test(None);
    let pin_hwnd = pin_real_window::real_pin_window_at(box_).expect("the pin's own window");

    let preview = CreateWindowExW(
        WINDOW_EX_STYLE::default(),
        w!("STATIC"),
        w!(""),
        WS_POPUP,
        NOWHERE,
        NOWHERE,
        320,
        240,
        None,
        None,
        None,
        None,
    )
    .expect("a window of the test's own");
    PREVIEW_HWND.store(preview.0 as isize, Ordering::SeqCst);

    (pin_hwnd, preview)
}

/// A wheel frame presents into the window the pin stands in: `step_pin_zoom` calls
/// `render_pinned_preview_at(pinned_window(), ...)`, whose `UpdateLayeredWindow` sets picture, size
/// and place in one call.
///
/// Regression: picture-pin wheel frames were painted into the hover preview window (down for an
/// own-window pin); the next tick restore then stretched the old surface into the new box via
/// `MoveWindow` before repaint, shaking the window on every frame zooming below the fit. Test:
/// off-screen 320x240 own-window pin, `toward = 352`, `step_pin_zoom(0.05)` -> pin window rect ==
/// plan content (not 320x240) and preview rect unchanged.
#[test]
fn a_wheel_frame_sizes_the_window_the_pin_stands_in() {
    let _room = the_room_to_itself();

    let previous_own = pin_is_its_own_window();
    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);

    let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
    // Mid-travel state: filling 320x240, toward 352.0 (`pin_zoom_release` lands drawn ~341.9 this frame).
    let mut travel = PinZoom::filling(box_);
    travel.toward = 352.0;
    let (pin_hwnd, preview) = unsafe { a_picture_pin_in_a_window_of_its_own(box_, travel) };

    unsafe { step_pin_zoom(0.05) };

    let content = pin_state()
        .and_then(|state| state.pin().map(|pin| pin.content))
        .expect("the pin that is up");
    assert_ne!(
        content, box_,
        "a frame of a travel is a box of its own, so something was sized by it"
    );
    assert_eq!(
        unsafe { window_rect(pin_hwnd) },
        content,
        "the pin's own window is the window the frame is drawn into, and the one call that draws it \
         is the one that sizes it"
    );
    assert_eq!(
        unsafe { window_rect(preview) },
        (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240),
        "and the hover's window is left where it stands: the pin's picture is not the hover's"
    );

    // SAFETY: both windows are this test's own; every global written above is restored here.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
        let _ = DestroyWindow(preview);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

/// The tick's restore puts an own-window pin back only when its window was hidden: `the_pin_owes_a_show`
/// checks `!IsWindowVisible(hwnd)` for an own-window pin — a Shell-minimized `IsIconic` window is
/// still visible and stays down to its taskbar button. `the_pin_window_is_down` (`!visible` or
/// `IsIconic`) is the preview-window branch only.
///
/// Regression: the tick used `the_pin_window_is_down`, undoing every real minimize a tick later —
/// the taskbar button could restore but never minimize. Test covers visible (false), `SC_MINIMIZE`
/// iconic (false), `SW_HIDE` hidden (true), loading-frame hold (`pin_awaits_its_first_frame`, false
/// until `loading_start` clears), then `show_pinned_window` restores to `box_`.
///
/// Every global written here (`CURRENT_MEDIA`, `REAL_PIN_HWND`, `PIN_IS_ITS_OWN_WINDOW`,
/// `PREVIEW_HWND`, the pin, both windows) is restored by a `Drop` guard, so a failing assertion
/// cannot leak stale handles or a loading media into the next tests (`bf3-d` #10-#13).
#[test]
fn the_tick_puts_up_a_pin_only_where_something_hid_its_window() {
    let _room = the_room_to_itself();

    let _pin_put_back = PutBack(take_pin_for_a_test());
    let _media_put_back = CurrentMediaPutBack::take();
    let _preview_put_back = PreviewHwndPutBack::take();
    let _own_put_back = PinIsItsOwnWindowPutBack::take();
    let _real_pin_put_back = RealPinWindowPutBack::take();

    let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
    let (pin_hwnd, preview) =
        unsafe { a_picture_pin_in_a_window_of_its_own(box_, PinZoom::filling(box_)) };
    let _pin_window_put_back = DestroyWindowOnDrop(pin_hwnd);
    let _preview_window_put_back = DestroyWindowOnDrop(preview);
    // Show off-screen (`NOWHERE`) without activating: visible state the gate is asked about, no window
    // of the user's.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_SHOWNOACTIVATE);
    }

    // Any non-desktop foreground passes `foreground_is_the_desktop` in `the_pin_owes_a_show`; use the
    // hidden preview window.
    let foreground = preview;

    assert!(
        !the_pin_owes_a_show(pin_hwnd, foreground),
        "a pin whose own window is on the screen is not one to put up again, though the hover's \
         window is down"
    );

    // Shell minimize: WM_SYSCOMMAND / SC_MINIMIZE (taskbar button while pin is front, Show Desktop) ->
    // IsIconic true, still visible.
    unsafe {
        let _ = SendMessageW(
            pin_hwnd,
            WM_SYSCOMMAND,
            WPARAM(SC_MINIMIZE as usize),
            LPARAM(0),
        );
    }
    assert!(
        unsafe { IsIconic(pin_hwnd) }.as_bool(),
        "the Shell's ask puts the pin's own window down, which is the button the pin wears"
    );
    assert!(
        !the_pin_owes_a_show(pin_hwnd, foreground),
        "and a pin the Shell minimized is the Shell's to bring back: a tick that put it up again is a \
         taskbar button that can restore and never minimize"
    );

    // Hidden state (`SW_HIDE`): an own-window pin with !IsWindowVisible is what the tick restores.
    unsafe {
        let _ = ShowWindow(pin_hwnd, SW_HIDE);
    }
    assert!(
        the_pin_owes_a_show(pin_hwnd, foreground),
        "a pin whose window was hidden is one the tick puts back up"
    );

    // Loading-frame hold: `CURRENT_MEDIA` with `loading_start: Some` (`create_loading_media`) makes
    // `pin_awaits_its_first_frame` true -> `the_pin_owes_a_show` false even when hidden; clearing
    // `loading_start` makes the window owed again (see
    // `src/ui/preview_window/pin_lifecycle.rs::pin_awaits_its_first_frame`). The slot is held by
    // `_media_put_back` above, which restores the previous media even if an assertion fails.
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = Some(create_loading_media(320, 240));
    }
    assert!(
        !the_pin_owes_a_show(pin_hwnd, foreground),
        "a pin awaiting its first frame is down on purpose, and the restore leaves it down"
    );
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        if let Some(media) = current.as_mut() {
            media.loading_start = None;
        }
    }
    assert!(
        the_pin_owes_a_show(pin_hwnd, foreground),
        "and with the frame landed the window is owed again"
    );

    // The show: `show_pinned_window(pinned_window())` brings pin_hwnd back visible/non-iconic at `box_`.
    unsafe { show_pinned_window(pinned_window()) };
    assert!(!the_pin_window_is_down(pin_hwnd), "the pin comes back up");
    assert_eq!(
        unsafe { window_rect(pin_hwnd) },
        box_,
        "and it comes back where it stood rather than wherever the Shell left it minimized"
    );

    // The `Drop` guards above restore `CURRENT_MEDIA`, `REAL_PIN_HWND`, `PIN_IS_ITS_OWN_WINDOW`,
    // `PREVIEW_HWND` and the pin, and destroy both windows, even if an assertion above fails.
}

/// A road holding the hover's handle paints the window the pin stands in: `render_layered_preview`
/// chooses `pinned_window()` when `pinned()`, never its `hwnd` argument (`src/ui/preview_window/paint.rs`).
///
/// Regression: pin paints (spinner, playhead, relayout, menu dismiss) went into the hover window,
/// invisible for an own-window pin; only the tick restore reached the screen, repainting the pin at
/// its old stated box. Test moves `pin.content` to 352x264 without a paint, calls
/// `render_layered_preview(preview)` -> pin window rect == grown, preview rect unchanged at `box_`.
#[test]
fn a_paint_asked_for_the_hover_reaches_the_window_the_pin_stands_in() {
    let _room = the_room_to_itself();

    let previous_own = pin_is_its_own_window();
    let previous_pin = take_pin_for_a_test();
    let previous_window = pin_real_window::real_pin_window();
    let previous_preview = PREVIEW_HWND.load(Ordering::SeqCst);

    let box_ = (NOWHERE, NOWHERE, NOWHERE + 320, NOWHERE + 240);
    let (pin_hwnd, preview) =
        unsafe { a_picture_pin_in_a_window_of_its_own(box_, PinZoom::filling(box_)) };

    // State changed without a presented frame: pin.content = grown (352x264) while pin_hwnd still stands
    // at box_ (320x240); the paint must size the pin's window to grown.
    let grown = (box_.0, box_.1, box_.0 + 352, box_.1 + 264);
    pin_state()
        .and_then(|mut pinned| pinned.pin_mut().map(|pin| pin.content = grown))
        .expect("the pin that is up");

    unsafe { render_layered_preview(preview) };

    assert_eq!(
        unsafe { window_rect(pin_hwnd) },
        grown,
        "the pin's own window is the window a pin's paint is drawn into, whatever handle the road had"
    );
    assert_eq!(
        unsafe { window_rect(preview) },
        box_,
        "and the hover's window is left where it stands: it is down, and it holds no picture of a pin"
    );

    // SAFETY: both windows are this test's own; every global written above is restored here.
    pin_real_window::stand_real_pin_window_for_a_test(previous_window);
    unsafe {
        let _ = DestroyWindow(pin_hwnd);
        let _ = DestroyWindow(preview);
    }
    PREVIEW_HWND.store(previous_preview, Ordering::SeqCst);
    pin_stands_in_its_own_window(previous_own);
    stand_pin(previous_pin);
}

#[test]
fn a_travel_is_placed_about_one_centre_and_never_half_a_pixel_either_side_of_it() {
    // Odd 401x301 box (centre (300.5,250.5)) grown 401..=520 one px per `pin_zoom_to` frame: every box
    // centre must stay within 0.5 px of the ideal float centre, with no A,B,A 3-frame pattern.
    //
    // WHY: the centre used to be re-read from the whole-pixel box each frame, dropping the .5 by integer
    // division so consecutive frames placed half a px either side (visible sideways shimmer). Current
    // rule keeps the float `PinZoom::centre` (`centred_on`) and never re-derives it from the rounded box.
    // All boxes stay inside 1000x800, so the desk clamp is a no-op.
    let seed = (100, 100, 501, 401);
    let ideal = centred_on(seed);
    let mut content = seed;
    let mut zoom = PinZoom::still((401.0, 301.0), (0.0, 0.0), ideal);
    let mut boxes = Vec::new();

    for drawn in 401..=520 {
        let plan = pin_zoom_to(
            &PinZoomInputs {
                content,
                zoom,
                dpi: DESK,
                room: bounds(),
                pointer: None,
            },
            drawn as f32,
            &display(),
        );

        content = plan.content;
        zoom = plan.zoom;
        boxes.push(content);
    }

    assert_eq!(
        boxes[0], seed,
        "the box the notch found is the box the travel starts from"
    );

    for (at, window) in boxes.iter().enumerate() {
        let centre = centred_on(*window);
        assert!(
            (centre.0 - ideal.0).abs() <= 0.5 && (centre.1 - ideal.1).abs() <= 0.5,
            "the box at frame {at} is centred at {centre:?}, not within half a pixel of {ideal:?}"
        );
    }

    // No 3-frame A,B,A: centres[i] == centres[i+2] != centres[i+1] means the box stepped one way then
    // back.
    let centres: Vec<(f32, f32)> = boxes.iter().map(|window| centred_on(*window)).collect();
    for (at, three) in centres.windows(3).enumerate() {
        assert!(
            !(three[2] == three[0] && three[1] != three[0]),
            "the window's centre came back to {:?} at frame {at} after {:?}: it is placed by the \
             whole-pixel box rather than by the one centre a travel is owed",
            three[2],
            three[1]
        );
    }
}

#[test]
fn a_notch_on_a_box_a_hand_has_just_moved_zooms_about_where_the_hand_left_it() {
    // Box hand-left at (100,100,530,430) = 430x330, centre (315,265) whole px; still drawn 430x330, one
    // notch toward 430*1.1 = 473. Up to 30 frames at 0.016 s: each box centre within 0.5 px of
    // (315,265), box only grows (left <= 100, right >= 530), no A,B,A shimmer, drawn passes 430. Desk
    // clamp is a no-op (box stays well inside 1000x800).
    let left_behind = (100, 100, 530, 430);
    let left_where = centred_on(left_behind);
    let mut zoom = PinZoom::still((430.0, 330.0), (0.0, 0.0), left_where);
    let mut content = left_behind;

    zoom.toward = 430.0 * PIN_ZOOM_PER_NOTCH;

    let mut centres = Vec::new();
    let mut grown = false;

    for frame in 0..30 {
        let plan = pin_zoom_step(
            &PinZoomInputs {
                content,
                zoom,
                dpi: DESK,
                room: bounds(),
                pointer: None,
            },
            0.016,
            &display(),
        );

        let Some(plan) = plan else { break };

        content = plan.content;
        zoom = plan.zoom;
        grown |= zoom.drawn.0 > 430.0;

        let centre = centred_on(content);
        assert!(
            (centre.0 - left_where.0).abs() <= 0.5 && (centre.1 - left_where.1).abs() <= 0.5,
            "frame {frame} put the box's middle at {centre:?}, not within half a pixel of where the \
             hand left it, {left_where:?}"
        );
        assert!(
            content.0 <= left_behind.0 && content.2 >= left_behind.2,
            "frame {frame} grew the box off to one side: {content:?} of {left_behind:?}"
        );
        centres.push(centre);
    }

    assert!(grown, "the box the hand left is the box the notch grew");

    for (at, three) in centres.windows(3).enumerate() {
        assert!(
            !(three[2] == three[0] && three[1] != three[0]),
            "the box's middle came back to {:?} at frame {at} after {:?}: the notch is placed by the \
             box the hand left rather than about it",
            three[2],
            three[1]
        );
    }
}

#[test]
fn a_hand_that_carries_a_window_carries_the_centre_by_the_distance_it_moved() {
    // A Move changes no size, so `PinZoom::carried` shifts `centre` by the moved delta: carried(-40,25)
    // moves centre (315,265) -> (275,290) and a 430-wide placement lands at (60,125,490,455) — exactly
    // the box moved 40 left, 25 down. Only `carried` moves centre by a delta (other writers reseat it
    // on a box: `still`/`filling`, `reseat`); a wrong sign would grow about a point the hand never set.
    // Called from `src/ui/preview_window/pin_geometry.rs::apply_pin_drag` Move branch.
    let was = (100, 100, 530, 430);
    let mut zoom = PinZoom::still((430.0, 330.0), (0.0, 0.0), centred_on(was));
    zoom.carried((-40, 25));

    let plan = pin_zoom_to(
        &PinZoomInputs {
            content: was,
            zoom,
            dpi: DESK,
            room: bounds(),
            pointer: None,
        },
        430.0,
        &display(),
    );

    assert_eq!(plan.content, (60, 125, 490, 455));
}

#[test]
fn a_travel_moves_every_edge_one_way_and_never_back() {
    // A travel is one-directional per edge: growing opens left/top up-left and right/bottom down-right;
    // shrinking closes the same way; an edge reversing is window shake. Seeds 400x300 and 480x270
    // centred at (500,400) in 1000x800; drawn grows by 2.5 px/frame for 400 frames to +1000 px then
    // back: out boxes monotonic expanding, back boxes monotonic shrinking, max out width == cap 1000,
    // final box == seed. Clamp is a no-op (boxes stay within the desk; cap 1000 wide fits).
    for seed in [(300, 250, 700, 550), (260, 265, 740, 535)] {
        let (width, height) = region_size(seed);
        let drawn = width as f32;
        let mut content = seed;
        let mut zoom = PinZoom::still((drawn, height as f32), (0.0, 0.0), centred_on(seed));
        let mut boxes = Vec::new();

        let frame = |drawn: f32, content: &mut ScreenRegion, zoom: &mut PinZoom| {
            let plan = pin_zoom_to(
                &PinZoomInputs {
                    content: *content,
                    zoom: *zoom,
                    dpi: DESK,
                    room: bounds(),
                    pointer: None,
                },
                drawn,
                &display(),
            );
            *content = plan.content;
            *zoom = plan.zoom;
            plan.content
        };

        // 400 frames out + 400 back from drawn width (2.5 px per frame, +1000 px total): takes either shape
        // well past its cap 1000 and back. `out` includes the turning point at index 400 shared with `back`.
        for step in 0..=400 {
            boxes.push(frame(drawn + step as f32 * 2.5, &mut content, &mut zoom));
        }
        for step in (0..=400).rev() {
            boxes.push(frame(drawn + step as f32 * 2.5, &mut content, &mut zoom));
        }

        let out = &boxes[..=400];
        let back = &boxes[400..];

        for (at, pair) in out.windows(2).enumerate() {
            let (was, is) = (pair[0], pair[1]);
            assert!(
                is.0 <= was.0 && is.1 <= was.1 && is.2 >= was.2 && is.3 >= was.3,
                "the box at frame {at} on the way out moved an edge back: {is:?} of {was:?}"
            );
        }
        for (at, pair) in back.windows(2).enumerate() {
            let (was, is) = (pair[0], pair[1]);
            assert!(
                is.0 >= was.0 && is.1 >= was.1 && is.2 <= was.2 && is.3 <= was.3,
                "the box at frame {at} on the way back moved an edge out: {is:?} of {was:?}"
            );
        }

        assert_eq!(
            out.iter().map(|box_| region_size(*box_).0).max(),
            Some(1000),
            "the travel reached the cap, where the window stops and the picture does not"
        );
        assert_eq!(
            *boxes.last().unwrap(),
            seed,
            "and the travel back in lands the box it started from"
        );
    }
}

#[test]
fn a_box_keeps_its_place_for_exactly_as_long_as_it_keeps_its_size() {
    // Slow travel from still 400x300, drawn 400 -> 500 in 0.2 px frames (501 samples, centre (500,400),
    // `pin_zoom_to` directly; desk clamp no-op):
    // - if size unchanged, box must be identical (no slide at constant size);
    // - else |size delta| <= 2 and each edge moves <= 1 px.
    // WHY: reading the centre off a rounded box each frame slides the box half a px at a time (reads as
    // moving, not resizing); a size rounded away from ideal freezes then jumps.
    let seed = (300, 250, 700, 550);
    let mut content = seed;
    let mut zoom = PinZoom::still((400.0, 300.0), (0.0, 0.0), centred_on(seed));
    let mut last: Option<ScreenRegion> = None;

    for step in 0..=500 {
        let plan = pin_zoom_to(
            &PinZoomInputs {
                content,
                zoom,
                dpi: DESK,
                room: bounds(),
                pointer: None,
            },
            400.0 + step as f32 * 0.2,
            &display(),
        );

        content = plan.content;
        zoom = plan.zoom;

        if let Some(was) = last {
            let (size, was_size) = (region_size(content), region_size(was));

            if size == was_size {
                assert_eq!(
                    content, was,
                    "the box moved with its size held at {size:?}: {content:?} of {was:?}"
                );
            } else {
                assert!(
                    (size.0 - was_size.0).abs() <= 2 && (size.1 - was_size.1).abs() <= 2,
                    "the box jumped by {:?} in one frame: {content:?} of {was:?}",
                    (size.0 - was_size.0, size.1 - was_size.1)
                );
                assert!(
                    (content.0 - was.0).abs() <= 1
                        && (content.1 - was.1).abs() <= 1
                        && (content.2 - was.2).abs() <= 1
                        && (content.3 - was.3).abs() <= 1,
                    "an edge jumped more than a pixel in one frame: {content:?} of {was:?}"
                );
            }
        }

        last = Some(content);
    }
}

#[test]
fn a_box_held_at_the_desks_edge_never_takes_turns_between_two_answers() {
    // Monotonic travel + monotonic clamp = one direction per edge; once the work-area top clamps the
    // box, top stays `work_area.top` for the rest of the travel. Clamp is asked of this frame's
    // whole-pixel rect alone in `pin_zoom_to` (never the previous box), so no A,B,A tic is possible.
    // Seed (300,40,700,340) in the 1000x800 work area, drawn 400 -> 1000 at 1 px/frame (601 samples):
    // top starts 40 px clear and is pinned at `work_area.top` partway out.
    let seed = (300, 40, 700, 340);
    let work_area = bounds();
    let mut content = seed;
    let mut zoom = PinZoom::still((400.0, 300.0), (0.0, 0.0), centred_on(seed));
    let mut boxes = Vec::new();

    for step in 0..=600 {
        let plan = pin_zoom_to(
            &PinZoomInputs {
                content,
                zoom,
                dpi: DESK,
                room: work_area,
                pointer: None,
            },
            400.0 + step as f32,
            &display(),
        );

        content = plan.content;
        zoom = plan.zoom;
        boxes.push(content);
    }

    // Outward monotonic: every edge opens or holds on every frame.
    for (at, pair) in boxes.windows(2).enumerate() {
        let (was, is) = (pair[0], pair[1]);
        assert!(
            is.0 <= was.0 && is.1 <= was.1 && is.2 >= was.2 && is.3 >= was.3,
            "frame {at} on the way out moved an edge back: {is:?} of {was:?}"
        );
    }

    // Once pinned, top == work_area.top on every later frame (pinned > 0: the seed starts clear of it).
    let pinned = boxes
        .iter()
        .position(|box_| box_.1 == work_area.top)
        .expect("the travel runs out past the work area's top edge");
    assert!(
        pinned > 0,
        "the seed stands clear of the edge, so the pin is the travel's and not its start"
    );
    for (at, box_) in boxes.iter().enumerate().skip(pinned) {
        assert_eq!(
            box_.1, work_area.top,
            "frame {at} came back off the top edge the desk pinned at frame {pinned}"
        );
    }
}
