//! Wheel notches over a pinned animated picture's pace control (`PinFps`): a notch inside
//! `PIN_FPS_REGION` is the pace's, never the picture's zoom; it moves exactly one frame/s, applied as a
//! glide (`set_pin_fps_target` -> `ramp_pin_fps`), and a hand-drag (`set_pin_fps`) re-bases the carry
//! the next notch adds to.

use super::*;

// Message shape `src/shell/wheel_input.rs::wheel_hook_proc` receives for a low-level mouse message
// (`HC_ACTION`, `WM_MOUSEWHEEL` plus `MSLLHOOKSTRUCT` in `lparam`).
use windows::Win32::Foundation::{LPARAM, LRESULT, POINT, WPARAM};
use windows::Win32::UI::WindowsAndMessaging::{HC_ACTION, MSLLHOOKSTRUCT, WM_MOUSEWHEEL};

/// Fixture: overlay-chrome pin at content `(100, 100, 500, 400)` with a settled `PinZoom` at 1.0, a
/// `transport_animated` bar, `PinFps::detected = 24.0`, pace panel open per `open`.
fn a_pinned_picture_with_its_pace_panel_up(open: bool) -> PinnedPreview {
    let content = (100, 100, 500, 400);
    let mut pin = with_pin_zoom(overlay_pin(content, PinChrome::always()), 1.0);
    pin.transport_bar = true;
    pin.transport_animated = true;
    pin.fps = PinFps {
        detected: 24.0,
        open,
        ..PinFps::default()
    };
    pin
}

/// Feed one upward notch (`mouseData = WHEEL_DELTA << 16`) at window-client `(x, y)` to
/// `wheel_hook_proc(HC_ACTION, WM_MOUSEWHEEL, &info)` and return its answer (`LRESULT(1)` = swallowed).
fn turn_a_notch_at(window: ScreenRegion, x: i32, y: i32) -> LRESULT {
    let info = MSLLHOOKSTRUCT {
        pt: POINT {
            x: window.0 + x,
            y: window.1 + y,
        },
        mouseData: (WHEEL_DELTA as u32) << 16,
        flags: 0,
        time: 0,
        dwExtraInfo: 0,
    };
    unsafe {
        crate::shell::wheel_input::wheel_hook_proc(
            HC_ACTION as i32,
            WPARAM(WM_MOUSEWHEEL as usize),
            LPARAM(&info as *const MSLLHOOKSTRUCT as isize),
        )
    }
}

/// Stand `pin` and the hook's facts for it, returning `(window_box, width, 0)`.
/// `publish_pin_always_on_top(true)` stands `PIN_KEYS_TOPMOST` and `publish_preview_under_the_pointer(false)`
/// clears the pointer rule, so `preview_takes_the_wheel` accepts the pin's published boxes without a
/// real foreground window; `stand_pin` (`install`) publishes `PIN_FPS_REGION`. `PIN_ZOOM_REGION` is
/// published to the whole pin box (`pin_zoom_keep_alive_try`), so the pace region has to win over it.
/// Both deltas are drained so assertions below read only this notch.
fn stand_the_pace_pin(pin: PinnedPreview) -> (ScreenRegion, i32, i32) {
    crate::app::seam::publish_pin_always_on_top(true);
    crate::app::seam::publish_preview_under_the_pointer(false);
    let window = pin.window_box();
    let (width, _) = pin.window_size();
    stand_pin(Some(pin));
    // `PIN_ZOOM_REGION` claims the whole pin box (`pin_zoom_keep_alive_try`); the hook checks
    // `PIN_FPS_REGION` before it (`wheel_hook_proc`), so a pace notch is never also a zoom.
    crate::app::seam::PIN_ZOOM_REGION.publish(pin_model::pin_zoom_keep_alive_try());
    let _ = crate::app::seam::take_pin_fps_delta();
    let _ = crate::app::seam::take_pin_zoom_delta();
    (window, width, 0)
}

fn put_the_room_back(previous_pin: Option<PinnedPreview>) {
    crate::app::seam::publish_pin_always_on_top(false);
    crate::app::seam::PIN_ZOOM_REGION.publish(None);
    stand_pin(None);
    stand_pin(previous_pin);
}

/// Wheel-unit pace one notch asks for from `pace`, the tick's own arithmetic (`fps_wheel_base_units`
/// -> `fps_after_wheel_delta(.., WHEEL_DELTA, current_animated_fps_max())`); one notch is
/// `WHEEL_FPS_UNITS_PER_FRAME` = one frame/s.
fn ask_for_a_notch(pace: u32, carry: Option<i64>) -> i64 {
    let base = fps_wheel_base_units(carry, pace);
    fps_after_wheel_delta(base, WHEEL_DELTA, current_animated_fps_max())
}

/// Run `ramp_pin_fps` until `PinFps::target` clears (at most 60 ticks), answering `(ticks, pace())`;
/// panics if the glide never lands.
fn glide_to_the_end() -> (u32, u32) {
    let held = || {
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.fps))
            .expect("the pin the test stands")
    };
    for ticks in 1..=60 {
        ramp_pin_fps();
        if held().target.is_none() {
            return (ticks, held().pace());
        }
    }
    panic!("the glide never landed");
}

/// The tick's half of a notch (`event_loop::run_preview_window` fps drain): read `pin_fps_pace()`, add
/// one `WHEEL_DELTA` through `ask_for_a_notch`, begin the glide with `set_pin_fps_target`; returns the
/// pace before the notch.
fn take_the_notch_the_hook_left() -> u32 {
    let pace = pin_fps_pace().expect("a pin's pace");
    let units = ask_for_a_notch(pace, None);
    set_pin_fps_target(units);
    pace
}

/// A notch over the pace button counts as `PIN_FPS_DELTA` (`WHEEL_DELTA`), not `PIN_ZOOM_DELTA`, is
/// swallowed (`LRESULT(1)`) so the listing behind does not scroll, and the tick's glide lands on
/// `pace + 1` within a handful of ticks.
/// XREF: `src/ui/preview_window/pin_input.rs::publish_pin_fps_region`,
/// `src/ui/preview_window/pin_chrome_layout.rs::ramp_pin_fps`.
#[test]
fn a_wheel_notch_over_the_pace_button_is_the_paces_and_moves_one_frame_a_notch() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let pin = a_pinned_picture_with_its_pace_panel_up(false);
    let button = pinned_fps_button(&pin).expect("a picture that plays carries a pace button");
    let (window, _, _) = stand_the_pace_pin(pin);

    let swallowed = turn_a_notch_at(
        window,
        (button.left + button.right) / 2,
        (button.top + button.bottom) / 2,
    );

    assert_eq!(
        crate::app::seam::take_pin_fps_delta(),
        WHEEL_DELTA,
        "the notch over the button is the pace being turned"
    );
    assert_eq!(
        crate::app::seam::take_pin_zoom_delta(),
        0,
        "and it is not also the picture being zoomed"
    );
    assert_eq!(
        swallowed,
        LRESULT(1),
        "and it is not left for the listing behind the pin"
    );

    // The notch is a glide, not a step: `target` is set on the first tick and `ramp_pin_fps` closes
    // `PIN_VOLUME_RAMP_SHARE` of the gap per tick (at least one fine unit) until `pace + 1`.
    let pace = take_the_notch_the_hook_left();
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.fps.target.is_some()))
            .unwrap_or(false),
        "the notch is a glide rather than a step"
    );
    let (ticks, landed) = glide_to_the_end();
    assert_eq!(landed, pace + 1, "one notch is one frame a second");
    assert!(
        ticks <= 20,
        "and it lands within a few ticks of the pin's own wait: {ticks}"
    );

    put_the_room_back(previous_pin);
}

/// The same notch over the open pace panel: the panel floats over the picture `PIN_ZOOM_REGION` claims
/// whole, so `PIN_FPS_REGION` (button + open panel, `publish_pin_fps_region`) must be asked first and
/// take the notch as pace.
#[test]
fn a_wheel_notch_over_the_open_pace_panel_is_the_paces() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let pin = a_pinned_picture_with_its_pace_panel_up(true);
    let panel = pinned_fps_panel(&pin)
        .expect("a picture that plays carries a pace panel")
        .panel;
    let (window, _, _) = stand_the_pace_pin(pin);

    let swallowed = turn_a_notch_at(
        window,
        (panel.left + panel.right) / 2,
        (panel.top + panel.bottom) / 2,
    );

    assert_eq!(
        crate::app::seam::take_pin_fps_delta(),
        WHEEL_DELTA,
        "the notch over the panel is the pace's"
    );
    assert_eq!(
        crate::app::seam::take_pin_zoom_delta(),
        0,
        "and the picture is not zoomed under it"
    );
    assert_eq!(swallowed, LRESULT(1));

    put_the_room_back(previous_pin);
}

/// A notch elsewhere on the picture is the zoom's (`PIN_ZOOM_DELTA`), not the pace's, and is still
/// swallowed.
#[test]
fn a_wheel_notch_over_the_picture_itself_is_still_the_zoom() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    // The panel is open, so `PIN_FPS_REGION` is the union of panel and button
    // (`publish_pin_fps_region`); `(200, 20)` lies inside `PIN_ZOOM_REGION` (the whole pin box) and
    // outside both.
    let pin = a_pinned_picture_with_its_pace_panel_up(true);
    let content = pin.content;
    let (window, _, _) = stand_the_pace_pin(pin);

    let swallowed = turn_a_notch_at(window, (content.2 - content.0) / 2, 20);

    assert_eq!(
        crate::app::seam::take_pin_zoom_delta(),
        WHEEL_DELTA,
        "a notch off both controls is the picture being zoomed"
    );
    assert_eq!(
        crate::app::seam::take_pin_fps_delta(),
        0,
        "and the pace is left where it was"
    );
    assert_eq!(swallowed, LRESULT(1), "and it is still the pin's to take");

    put_the_room_back(previous_pin);
}

/// A wheel-asked pace glides: `ramp_pin_fps` moves `PinFps::applied` toward `PinFps::target` one tick
/// at a time, monotonically and never past the target, and lands on exactly one frame/s more; both
/// ends clamp (bottom 1, ceiling `current_animated_fps_max()`).
/// XREF: `src/ui/preview_window/pin_chrome_layout.rs::{set_pin_fps_target, ramp_pin_fps}`.
#[test]
fn a_wheel_notchs_pace_glides_to_its_target_and_holds_at_the_ends() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let pin = a_pinned_picture_with_its_pace_panel_up(true);
    stand_the_pace_pin(pin);

    let held = || {
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.fps))
            .expect("the pin the test stands")
    };

    let pace = pin_fps_pace().expect("a pin's pace");
    assert_eq!(pace, 24, "the file's own pace, in whole frames");

    let target = ask_for_a_notch(pace, None);
    set_pin_fps_target(target);
    assert_eq!(held().target, Some(target), "the notch is owed a glide");
    assert_eq!(
        pin_fps_pace(),
        Some(pace),
        "and the slider is still drawn where the pace is"
    );

    let mut applied = 0;
    let mut shown = pace;
    for ticks in 1..=60 {
        ramp_pin_fps();
        let fps = held();
        assert!(fps.applied >= applied, "the glide only ever climbs");
        assert!(fps.applied <= target, "and it never goes past the target");
        assert!(fps.pace() >= shown, "and the drawn pace with it");
        applied = fps.applied;
        shown = fps.pace();
        if fps.target.is_none() {
            break;
        }
        assert!(ticks < 60, "a one-frame notch is a handful of ticks");
    }
    assert_eq!(
        i64::from(held().wanted.expect("the landed pace")),
        i64::from(pace) + 1,
        "one notch is one frame a second, exactly"
    );
    assert_eq!(
        held().applied,
        i64::from(pace + 1) * WHEEL_FPS_UNITS_PER_FRAME
    );

    // The clamps hold at both ends: `fps_after_wheel_delta` clamps to 1..=`current_animated_fps_max()`
    // (`WHEEL_FPS_UNITS_PER_FRAME` per frame/s).
    let max = current_animated_fps_max();
    assert_eq!(
        fps_from_wheel_units(fps_after_wheel_delta(
            WHEEL_FPS_UNITS_PER_FRAME,
            -WHEEL_DELTA,
            max
        )),
        1,
        "a notch down at the bottom stays at one"
    );
    assert_eq!(
        fps_from_wheel_units(fps_after_wheel_delta(
            i64::from(max) * WHEEL_FPS_UNITS_PER_FRAME,
            WHEEL_DELTA,
            max
        )),
        max,
        "and one up at the top stays at the ceiling"
    );

    // A pin already at the ceiling glides to the ceiling, not past it.
    set_pin_fps(max);
    let target = ask_for_a_notch(max, None);
    set_pin_fps_target(target);
    let (_, landed) = glide_to_the_end();
    assert_eq!(landed, max, "the glide lands on the ceiling, not past it");

    put_the_room_back(previous_pin);
}

/// A hand-drag after a notch (`set_pin_fps`) drops the glide (`target = None`, `applied` re-based in
/// wheel units) and `fps_wheel_base_units(Some(carry), 40)` re-bases on the dragged pace because the
/// old carry (25 frames) still rounds to 25 != 40, so the next notch adds to 40, not the old target.
#[test]
fn a_dragged_knob_after_a_notch_re_bases_the_wheel() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();

    let pin = a_pinned_picture_with_its_pace_panel_up(true);
    stand_the_pace_pin(pin);

    // A notch the loop has taken: `carry` is the wheel's target (`25 * WHEEL_FPS_UNITS_PER_FRAME`).
    let carry = ask_for_a_notch(24, None);
    set_pin_fps_target(carry);
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().map(|pin| pin.fps.target.is_some()))
            .unwrap_or(false),
        "the glide is in flight"
    );

    // A hand on the knob is a pace in hand, not a wheel request: `set_pin_fps` clears the glide and
    // re-bases `applied`; the next notch's `fps_wheel_base_units` must re-base the stale carry on it.
    set_pin_fps(40);
    let held = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.fps))
        .expect("the pin the test stands");
    assert_eq!(held.wanted, Some(40), "the drag is played at once");
    assert_eq!(held.target, None, "with nothing left to glide toward");
    assert_eq!(
        held.applied,
        40 * WHEEL_FPS_UNITS_PER_FRAME,
        "the glide starts from the pace in hand"
    );

    let base = fps_wheel_base_units(Some(carry), 40);
    let units = fps_after_wheel_delta(base, WHEEL_DELTA, current_animated_fps_max());
    assert_eq!(
        fps_from_wheel_units(units),
        41,
        "the pace the drag set plus one notch is that pace plus one"
    );

    // The next notch glides from 40 to 41 with no jump back to the old wheel target.
    set_pin_fps_target(units);
    let (_, landed) = glide_to_the_end();
    assert_eq!(landed, 41);

    put_the_room_back(previous_pin);
}

/// A double press on the pace panel resets the pace to the file's own (`reset_pin_fps`): the pair's
/// second press clears `wanted`/`target`, re-bases `applied` on `detected` (24) and clears
/// `AnimationPlayback::wanted`, leaving the panel open; the release between presses is stood in by
/// clearing `dragging`/`held` as `pinned_fps_release` does.
#[test]
fn a_double_press_on_the_pace_panel_puts_it_back_to_the_files_own() {
    let _room = the_room_to_itself();
    let previous_pin = take_pin_for_a_test();
    let previous_media = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());

    let mut pin = a_pinned_picture_with_its_pace_panel_up(true);
    pin.fps.wanted = Some(30);
    let panel = pinned_fps_panel(&pin)
        .expect("a picture that plays carries a pace panel")
        .panel;
    let content = pin.content;
    stand_the_pace_pin(pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        let mut media = create_loading_media(400, 300);
        media.media_type = MediaType::AnimatedGif;
        media.animation = AnimationPlayback {
            detected: 24.0,
            wanted: Some(30),
        };
        *current = Some(media);
    }

    let hwnd = HWND(0x1000 as *mut _);
    let window = a_window_at(content);
    let (x, y) = ((panel.left + panel.right) / 2, panel.top + 40);

    // Two presses on the same panel point inside `SM_CXDOUBLECLK`/`GetDoubleClickTime`: the second is
    // the pair (`pin_double_click_press` -> `pinned_fps_press(.., double_click = true)`). The release
    // between them is stood in by clearing `dragging`/`held`, the state `pinned_fps_release` clears.
    assert!(unsafe { pinned_press_on(hwnd, x, y, &window) });
    with_pin(|pin| {
        pin.fps.dragging = false;
        pin.fps.held = None;
    });
    assert!(unsafe { pinned_press_on(hwnd, x, y, &window) });

    let held = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.fps))
        .expect("the pin the test stands");
    assert_eq!(held.wanted, None, "the file plays at its own pace again");
    assert_eq!(held.target, None, "with nothing left to glide toward");
    assert_eq!(
        held.applied,
        fps_from_wheel_units(held.applied) as i64 * WHEEL_FPS_UNITS_PER_FRAME
    );
    assert_eq!(held.pace(), 24, "which is the pace the pin opened at");
    assert!(!held.dragging, "no knob is held by the pair");
    assert!(held.open, "and the panel it was pressed on stays up");
    assert_nothing_is_carried();

    if let Ok(current) = CURRENT_MEDIA.lock() {
        let media = current.as_ref().expect("the media the test stood");
        assert_eq!(
            media.animation.wanted, None,
            "and the picture on screen is played at the file's own pace"
        );
    }

    with_pin(|pin| pin.last_press = None);
    stand_pin(previous_pin);
    if let Ok(mut current) = CURRENT_MEDIA.lock() {
        *current = previous_media;
    }
}

/// The pair left no `PinDrag` in hand (`PinnedPreview::dragging` is `None`).
fn assert_nothing_is_carried() {
    assert!(
        pin_state()
            .and_then(|pinned| pinned.pin().and_then(|pin| pin.dragging))
            .is_none(),
        "the pair carries nothing"
    );
}
