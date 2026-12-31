use super::super::transport::VOLUME_PANEL_HEIGHT;
use super::*;

/// Test bar fixture: `clock` fixed to `clock_width(None, dpi)` (room for "--:--"), not the
/// duration under test; clock tests build `BarShape` and call `clock_width` themselves.
fn a_bar(width: i32, height: i32, dpi: u32, interactive: bool, animated: bool) -> BarShape {
    BarShape {
        width,
        height,
        dpi,
        interactive,
        animated,
        controllable: false,
        clock: clock_width(None, dpi),
    }
}

fn transport_layout(
    width: i32,
    height: i32,
    dpi: u32,
    interactive: bool,
    animated: bool,
) -> crate::text::pin_chrome::transport::TransportLayout {
    a_bar(width, height, dpi, interactive, animated).layout()
}

/// Test bar fixture for a picture that plays: `animated: true`, `interactive: false`,
/// `controllable: true` (own hold button; `src/text/pin_chrome/transport.rs::BarShape::controllable`).
fn picture_bar(width: i32, height: i32, dpi: u32) -> BarShape {
    BarShape {
        width,
        height,
        dpi,
        interactive: false,
        animated: true,
        controllable: true,
        clock: clock_width(None, dpi),
    }
}

fn transport_part_at(
    x: i32,
    y: i32,
    width: i32,
    height: i32,
    dpi: u32,
    interactive: bool,
    animated: bool,
) -> Option<TransportPart> {
    super::transport_part_at(a_bar(width, height, dpi, interactive, animated), x, y)
}

fn transport_share_at(
    x: i32,
    width: i32,
    height: i32,
    dpi: u32,
    interactive: bool,
    animated: bool,
) -> f64 {
    super::transport_share_at(a_bar(width, height, dpi, interactive, animated), x)
}

fn volume_popup_layout(width: i32, strip_top: i32, strip_height: i32, dpi: u32) -> VolumePopup {
    super::volume_popup_layout(width, strip_top, strip_height, dpi, clock_width(None, dpi))
}

/// `volume_popup_layout` (strip-relative) and `volume_popup_from_button` (window-relative) must
/// give identical panel/track rects — a sound card opens the same panel through
/// `pinned_volume_panel`/`pinned_volume_button` (`src/ui/preview_window/pin_input.rs`), so
/// placement must not drift.
#[test]
fn the_popup_hung_from_a_button_is_the_one_the_transport_bar_opens() {
    for (width, height, top) in [(600, 30, 0), (600, 40, 200), (320, 30, 55)] {
        for dpi in [96, 144] {
            let strip = transport_layout(width, height, dpi, true, false).volume;
            let button = RECT {
                top: strip.top + top,
                bottom: strip.bottom + top,
                ..strip
            };

            let panel = volume_popup_layout(width, top, height, dpi);
            let from_button = volume_popup_from_button(button, width, dpi);
            let (a, b) = (
                RECT {
                    left: panel.panel.left,
                    top: panel.panel.top,
                    right: panel.panel.right,
                    bottom: panel.panel.bottom,
                },
                RECT {
                    left: from_button.panel.left,
                    top: from_button.panel.top,
                    right: from_button.panel.right,
                    bottom: from_button.panel.bottom,
                },
            );
            assert_eq!(a, b, "{width}x{height} at dpi {dpi}");

            let groove = RECT {
                left: panel.track.left,
                top: panel.track.top,
                right: panel.track.right,
                bottom: panel.track.bottom,
            };
            let hung = RECT {
                left: from_button.track.left,
                top: from_button.track.top,
                right: from_button.track.right,
                bottom: from_button.track.bottom,
            };
            assert_eq!(groove, hung, "{width}x{height} at dpi {dpi}");

            // Panel stays within `0..=width`.
            assert!(panel.panel.right <= width && panel.panel.left >= 0);
            // ORDER: panel above button (`bottom <= button.top`) unless `button.top - gap < panel_height`,
            // where `popup_from_button`'s floor pins `panel.top == 0`.
            assert!(
                panel.panel.bottom <= button.top || panel.panel.top == 0,
                "the panel is not hung over the button it came out of"
            );
            // POPUP HEIGHT: the panel is `scaled(VOLUME_PANEL_HEIGHT, scale).max(8)` px tall, the
            // same formula both placement paths use (not a value read back from the same rect).
            let scale = DpiScale::from_dpi(dpi).factor();
            let expected_height = text_paint::scaled(VOLUME_PANEL_HEIGHT, scale).max(8);
            assert_eq!(
                panel.panel.bottom - panel.panel.top,
                expected_height,
                "{width}x{height} at dpi {dpi}"
            );
        }
    }
}

#[test]
fn a_clock_is_written_the_way_a_player_writes_one() {
    assert_eq!(clock_text(Some(7.4)), "0:07");
    assert_eq!(clock_text(Some(62.0)), "1:02");
    assert_eq!(clock_text(Some(3723.0)), "1:02:03");

    // CONTRACT: `clock_text` maps `None`, NaN and negative seconds to "--:--"; positive seconds
    // round to whole seconds (`M:SS`, or `H:MM:SS` past an hour).
    assert_eq!(clock_text(None), "--:--");
    assert_eq!(clock_text(Some(f64::NAN)), "--:--");
    assert_eq!(clock_text(Some(-1.0)), "--:--");
}

#[test]
fn the_buttons_sit_against_the_right_edge_in_the_order_windows_has_them() {
    let buttons = button_boxes(600, 30, 96, true, false);

    // ORDER (`src/text/pin_chrome/caption.rs::caption_button_kinds`, maximizable=true,
    // full_mode_offered=false): Previous, Next, OpenWith, OpenWithList, AlwaysOnTop, Detach,
    // Minimize, Maximize, Close. Right-packed suffix; Detach sits at the window-control seam.
    assert_eq!(buttons.len(), 9);
    assert_eq!(buttons[0].kind, CaptionButton::Previous);
    assert_eq!(buttons[1].kind, CaptionButton::Next);
    assert_eq!(buttons[2].kind, CaptionButton::OpenWith);
    assert_eq!(buttons[3].kind, CaptionButton::OpenWithList);
    assert_eq!(buttons[4].kind, CaptionButton::AlwaysOnTop);
    assert_eq!(buttons[5].kind, CaptionButton::Detach);
    assert_eq!(buttons[6].kind, CaptionButton::Minimize);
    assert_eq!(buttons[7].kind, CaptionButton::Maximize);
    assert_eq!(buttons[8].kind, CaptionButton::Close);
    for pair in buttons.windows(2) {
        assert!(pair[0].rect.left < pair[1].rect.left);
    }
    assert_eq!(buttons[8].rect.right, 600);

    // Indices 5..=8 (Detach, Minimize, Maximize, Close): 46 px boxes at 96 dpi, lefts
    // 416/462/508/554. Detach (416) took the slot AlwaysOnTop held before it was inserted.
    for (index, left) in [416, 462, 508, 554].into_iter().enumerate() {
        assert_eq!(
            buttons[index + 5].rect,
            RECT {
                left,
                top: 0,
                right: left + 46,
                bottom: 30,
            },
            "the window's button at {left} has moved"
        );
    }

    // OpenWithList (3) abuts AlwaysOnTop (4) with no gap; every caption box is 46 px wide.
    assert_eq!(buttons[3].rect.right, buttons[4].rect.left);
    for button in &buttons {
        assert_eq!(
            button.rect.right - button.rect.left,
            46,
            "a caption's buttons are one size"
        );
    }

    // `button_at`: `Close` at `left + 1` hits; (1, 5) and (close.left + 1, 40) hit nothing.
    let close = buttons[8].rect;
    assert_eq!(
        button_at(close.left + 1, 5, 600, 30, 96, true, false),
        Some(CaptionButton::Close)
    );
    assert_eq!(button_at(1, 5, 600, 30, 96, true, false), None);
    assert_eq!(
        button_at(close.left + 1, 40, 600, 30, 96, true, false),
        None
    );
}

#[test]
fn a_transport_bar_is_taken_hold_of_where_it_was_pressed() {
    let layout = transport_layout(800, 30, 96, true, false);
    let middle = (layout.bar.left + layout.bar.right) / 2;
    let share = transport_share_at(middle, 800, 30, 96, true, false);
    assert!(
        (share - 0.5).abs() < 0.05,
        "the middle of the bar is half of it"
    );

    // CONTRACT: `transport_share_at` clamps to `0.0..=1.0` (x <= `bar.left` -> 0.0, x >=
    // `bar.right` -> 1.0); a drag past an end cannot ask for an out-of-range second.
    assert_eq!(transport_share_at(0, 800, 30, 96, true, false), 0.0);
    assert_eq!(transport_share_at(800, 800, 30, 96, true, false), 1.0);
}

/// CONTRACT: every column `x` in `bar.left..bar.right` round-trips through `transport_share_at`
/// and the `paint_transport` thumb formula (`bar.left + round(bar_span * share)`). WHY: a
/// layout built at another height re-derives play-button width and track bounds — it diverges
/// at both ends while still agreeing at the centre.
#[test]
fn a_press_puts_the_thumb_under_the_hand_wherever_it_landed() {
    for (width, height, dpi) in [(800, 30, 96), (640, 40, 144), (480, 30, 96)] {
        let layout = transport_layout(width, height, dpi, true, false);
        let span = (layout.bar.right - layout.bar.left - 1).max(1);

        for x in layout.bar.left..layout.bar.right {
            let share = transport_share_at(x, width, height, dpi, true, false);
            // Mirrors `paint_transport`'s thumb row: `bar.left + round(bar_span(bar) * filled)`.
            let thumb = layout.bar.left + (f64::from(span) * share).round() as i32;

            assert_eq!(
                thumb, x,
                "at {width}x{height} dpi {dpi}, a press at {x} of [{}, {}) drew the thumb at {thumb}",
                layout.bar.left, layout.bar.right,
            );
        }

        // Last column (`bar.right - 1`) maps to share 1.0 (`bar_span = right - left - 1`), not a step
        // short: the last frame must be reachable there.
        assert_eq!(
            transport_share_at(layout.bar.right - 1, width, height, dpi, true, false),
            1.0,
            "the track's own last column is the end at {width}x{height} dpi {dpi}"
        );
    }
}

/// Volume is the far-end control on non-animated bars and answers presses regardless of
/// `interactive` (`transport_part_at` checks `!animated && inside(layout.volume)` before the
/// readout early-return; when `!animated`, `transport_layout` puts `volume` at `last`).
#[test]
fn the_volume_button_answers_on_a_bar_with_no_other_controls() {
    let live = transport_layout(800, 30, 96, true, false);
    let readout = transport_layout(800, 30, 96, false, false);

    // INVARIANT: `live.volume == readout.volume` (`last` box independent of `interactive`);
    // right edge is `width - scaled(10, scale)`, left of `total`.
    assert_eq!(live.volume, readout.volume);
    assert_eq!(
        live.volume.right,
        800 - 10,
        "against the strip's own padding"
    );
    assert!(
        live.volume.left > live.total.right,
        "the clocks end before it"
    );

    let x = (live.volume.left + live.volume.right) / 2;
    let y = (live.volume.top + live.volume.bottom) / 2;
    assert_eq!(
        transport_part_at(x, y, 800, 30, 96, true, false),
        Some(TransportPart::Volume)
    );
    assert_eq!(
        transport_part_at(x, y, 800, 30, 96, false, false),
        Some(TransportPart::Volume),
        "and on a bar whose player cannot be told anything"
    );

    // ORDER: `bar.right <= total.left` and `total.right <= volume.left`.
    assert!(readout.total.right <= readout.volume.left);
    assert!(readout.bar.right <= readout.total.left);
}

/// Volume popup geometry: panel centered over its button inside the window, groove centered in
/// the panel with knob-collar clearance; `volume_share_at` maps `track.bottom` -> 0.0 and
/// `track.top` -> 1.0. UNIT: level share `0.0..=1.0`, bottom-up.
#[test]
fn a_volume_popup_is_placed_over_its_button_and_read_bottom_up() {
    let (width, strip_top, strip_height) = (800, 400, 30);
    let popup = volume_popup_layout(width, strip_top, strip_height, 96);
    let button = transport_layout(width, strip_height, 96, true, false).volume;

    // Panel center == button center; bottom == `strip_top + button.top - VOLUME_PANEL_GAP`;
    // top >= 0; width == `VOLUME_PANEL_WIDTH`.
    assert_eq!(
        (popup.panel.left + popup.panel.right) / 2,
        (button.left + button.right) / 2,
        "the panel is centered on the button it was opened from"
    );
    assert_eq!(
        popup.panel.bottom,
        strip_top + button.top - VOLUME_PANEL_GAP
    );
    assert!(popup.panel.top >= 0);
    assert_eq!(
        popup.panel.right - popup.panel.left,
        VOLUME_PANEL_WIDTH,
        "the panel is the width a level is drawn in"
    );

    // Groove strictly inside panel and centered; ends inset by `VOLUME_PANEL_INSET` (14 logical
    // px), asserted `>= collar = ceil(VOLUME_THUMB_RADIUS + VOLUME_COLLAR_PIXELS)` (10 at 96 dpi).
    assert!(popup.track.left > popup.panel.left && popup.track.right < popup.panel.right);
    assert_eq!(
        (popup.track.left + popup.track.right) / 2,
        (popup.panel.left + popup.panel.right) / 2
    );

    let collar = (VOLUME_THUMB_RADIUS + VOLUME_COLLAR_PIXELS).ceil() as i32;
    let ends = popup.track.top - popup.panel.top;
    assert!(
        ends >= collar && popup.panel.bottom - popup.track.bottom >= collar,
        "the groove is held off each end of the panel by the knob and its collar"
    );

    // Panel hugs the knob: `beside = (panel_width - 2 * collar) / 2` in `1..=4` px (2 at 96 dpi);
    // top gap `ends` in `collar..=collar + 8` (14 at 96 dpi).
    let beside = (popup.panel.right - popup.panel.left - collar * 2) / 2;
    assert!(
        (1..=4).contains(&beside) && ends <= collar + 8,
        "the panel hugs the knob: {beside} beside it, {ends} past its ends"
    );

    // `volume_share_at`: bottom -> 0.0, top -> 1.0, midpoint ~0.5; off-track y clamps.
    assert_eq!(volume_share_at(popup.track.bottom, popup.track), 0.0);
    assert_eq!(volume_share_at(popup.track.top, popup.track), 1.0);
    let middle = (popup.track.top + popup.track.bottom) / 2;
    assert!((volume_share_at(middle, popup.track) - 0.5).abs() < 0.02);
    assert_eq!(volume_share_at(0, popup.track), 1.0);
    assert_eq!(volume_share_at(strip_top + strip_height, popup.track), 0.0);

    // `volume_thumb_row`: 100% -> `track.top`, 0% -> `track.bottom`; 50% row < 25% row.
    assert_eq!(volume_thumb_row(popup.track, 100), popup.track.top);
    assert_eq!(volume_thumb_row(popup.track, 0), popup.track.bottom);
    assert!(volume_thumb_row(popup.track, 50) < volume_thumb_row(popup.track, 25));
}

/// Panel centered on its button's midpoint and inside `0..=width` for the 96/144 dpi
/// `volume_popup_layout` fixtures and two standalone button rects via `volume_popup_from_button`.
#[test]
fn a_volume_popup_is_centered_on_its_button() {
    for (width, height, strip_top, dpi) in [
        (800, 30, 400, 96),
        (600, 40, 200, 144),
        (320, 30, 55, 96),
        (1920, 40, 100, 144),
    ] {
        let strip = transport_layout(width, height, dpi, true, false).volume;
        let button = RECT {
            top: strip.top + strip_top,
            bottom: strip.bottom + strip_top,
            ..strip
        };

        let popup = volume_popup_layout(width, strip_top, height, dpi);

        // Panel center == button center; panel within `0..=width`.
        assert_eq!(
            (popup.panel.left + popup.panel.right) / 2,
            (button.left + button.right) / 2,
            "{width}x{height} at dpi {dpi}"
        );
        assert!(
            popup.panel.left >= 0 && popup.panel.right <= width,
            "the panel is inside the window at {width}x{height} dpi {dpi}"
        );
    }

    // Same contract for a standalone button box (the path a sound card's volume button takes).
    for (button, width, dpi) in [
        (
            RECT {
                left: 100,
                top: 300,
                right: 130,
                bottom: 330,
            },
            800,
            96,
        ),
        (
            RECT {
                left: 40,
                top: 10,
                right: 88,
                bottom: 58,
            },
            200,
            144,
        ),
    ] {
        let popup = volume_popup_from_button(button, width, dpi);

        assert_eq!(
            (popup.panel.left + popup.panel.right) / 2,
            (button.left + button.right) / 2,
            "{width} wide at dpi {dpi}"
        );
        assert!(popup.panel.left >= 0 && popup.panel.right <= width);
    }
}

/// Narrow-window fixture (width 30 at 96 dpi, panel width 24): panel stays inside `0..=width`
/// and non-empty, track inside the panel with `track.bottom > track.top`. A window narrower than
/// the panel (`width < scaled(VOLUME_PANEL_WIDTH)`) is covered by
/// `a_volume_popup_shrinks_to_a_window_narrower_than_its_panel` below.
#[test]
fn a_volume_popup_is_kept_inside_a_narrow_window() {
    let width = 30;
    let popup = volume_popup_layout(width, 100, 30, 96);

    assert!(popup.panel.left >= 0 && popup.panel.right <= width);
    assert!(popup.panel.right > popup.panel.left);
    assert!(popup.track.left >= popup.panel.left);
    assert!(popup.track.bottom > popup.track.top);
}

/// A window narrower than the popup panel (`width < scaled(VOLUME_PANEL_WIDTH)`) shrinks the panel
/// to the window instead of letting its right edge overflow `width`: `panel.left == 0`,
/// `panel.right == width`, the groove stays inside the panel, and the panel keeps its height.
#[test]
fn a_volume_popup_shrinks_to_a_window_narrower_than_its_panel() {
    let button = RECT {
        left: 5,
        top: 100,
        right: 25,
        bottom: 130,
    };
    for (width, dpi) in [(20, 96), (12, 96), (30, 144), (20, 144)] {
        let scale = DpiScale::from_dpi(dpi).factor();
        let panel_width = text_paint::scaled(VOLUME_PANEL_WIDTH, scale);
        assert!(
            width < panel_width,
            "the fixture is narrower than the panel: {width} < {panel_width} at dpi {dpi}"
        );

        let popup = volume_popup_from_button(button, width, dpi);

        assert_eq!(
            popup.panel.left, 0,
            "a shrunk panel starts at the window's left edge at dpi {dpi}"
        );
        assert_eq!(
            popup.panel.right, width,
            "and ends at the window's right edge instead of overflowing it at dpi {dpi}"
        );
        assert!(
            popup.track.left >= popup.panel.left && popup.track.right <= popup.panel.right,
            "the groove stays inside the shrunk panel at dpi {dpi}"
        );
        assert_eq!(
            popup.panel.bottom - popup.panel.top,
            text_paint::scaled(VOLUME_PANEL_HEIGHT, scale).max(8),
            "the panel keeps the popup height at dpi {dpi}"
        );
        assert!(popup.track.bottom > popup.track.top);
    }
}

#[test]
fn the_parts_of_a_transport_bar_are_hit_where_they_are_drawn() {
    let layout = transport_layout(800, 30, 96, true, false);

    let play = (layout.play.left + layout.play.right) / 2;
    assert_eq!(
        transport_part_at(play, 15, 800, 30, 96, true, false),
        Some(TransportPart::Play)
    );

    let bar = (layout.bar.left + layout.bar.right) / 2;
    assert_eq!(
        transport_part_at(bar, 15, 800, 30, 96, true, false),
        Some(TransportPart::Seek)
    );

    // (2, 2) is left padding before `play` (`scaled(10, scale)`): nothing drawn, `None`.
    assert_eq!(transport_part_at(2, 2, 800, 30, 96, true, false), None);
}

/// Read-out bar fixture (`interactive: false, animated: false, controllable: false`): no button
/// slot, clocks start at `scaled(10, scale)` padding, track is longer by the missing button, and
/// `transport_part_at` returns `None` for the film-play slot and the track.
/// GOTCHA: no production pin has this shape — `src/ui/preview_window/pin_model.rs::pin_transport_live`
/// is true for `Video` and `NativeVideo`; animated pictures are `interactive: false`,
/// `controllable: true`.
#[test]
fn a_bar_with_no_controls_has_none_to_press() {
    let dead = transport_layout(800, 30, 96, false, false);
    let live = transport_layout(800, 30, 96, true, false);

    assert_eq!(dead.elapsed.left, 10, "the clock begins at the padding");
    assert_eq!(
        live.elapsed.left,
        dead.elapsed.left + (live.play.right - live.play.left) + 5,
        "a bar with a button begins after it"
    );

    // Without the button slot the elapsed clock starts at padding and the track spans wider;
    // shares still normalize over `bar_span(bar)` (`0.0..=1.0`), so the same file maps to any width.
    assert!(dead.bar.left < live.bar.left);
    assert!(
        dead.bar.right - dead.bar.left > live.bar.right - live.bar.left,
        "the space a button does not take is the track's"
    );

    // Read-out: `None` at the film play center and dead track center; live bar answers `Play`.
    let play = (live.play.left + live.play.right) / 2;
    let bar = (dead.bar.left + dead.bar.right) / 2;
    assert_eq!(transport_part_at(play, 15, 800, 30, 96, false, false), None);
    assert_eq!(transport_part_at(bar, 15, 800, 30, 96, false, false), None);
    assert_eq!(
        transport_part_at(play, 15, 800, 30, 96, true, false),
        Some(TransportPart::Play)
    );
}

/// CONTRACT: `draw_play_glyph` and `draw_track_step` (both directions) antialias slanted edges
/// via `fill_triangle` coverage blending — >10 partial pixels (`0 < channel < 255`) per mark; a
/// binary painter would show a staircase. XREF: `src/text/pin_chrome/transport.rs::draw_play_glyph`,
/// `draw_track_step`; `src/text/pin_chrome/primitives.rs::fill_triangle`.
#[test]
fn the_marks_with_a_slanted_edge_carry_a_share_of_the_ink() {
    const W: i32 = 32;
    const H: i32 = 24;
    // Fixture: white 255 background, black `[0, 0, 0]` ink. UNIT: 0 = full ink, 255 = none.
    let ink = [0u8, 0, 0];

    let mut play = vec![255u8; (W * H * 4) as usize];
    draw_play_glyph(&mut play, W, 16, 12, 9, ink);
    let mut on = vec![255u8; (W * H * 4) as usize];
    draw_track_step(&mut on, W, 16, 12, 14, ink, true);
    let mut back = vec![255u8; (W * H * 4) as usize];
    draw_track_step(&mut back, W, 16, 12, 14, ink, false);

    for (name, buffer) in [("play", play), ("the on step", on), ("the back step", back)] {
        let partial = buffer
            .as_chunks::<4>()
            .0
            .iter()
            .filter(|pixel| pixel[0] > 0 && pixel[0] < 255)
            .count();

        assert!(
            partial > 10,
            "{name} carries part of the ink in {partial} pixels only: a pixel an edge crosses \
             holds the area of the mark that is in it"
        );
    }
}

/// Render-only visual fixture (no assertions): writes play/pause/back/forward marks to
/// `scratch("transport-marks")` as `marks-{96dpi,192dpi}.png` (+ 4x `-x4.png` at 96 dpi via
/// `zoom` in `src/text/pin_chrome/tests.rs`) at the nominal sizes of
/// `src/text/pin_chrome/transport.rs::paint_card_control` (`size_in(..., 9)` play/pause, 12 steps).
/// WHY: marks are judged as a row — a wrong size or column-stepped corner shows beside neighbours.
#[test]
fn draws_the_marks_of_a_bar() {
    let dir = scratch("transport-marks");
    // Dark-theme fixture: background [24, 26, 32], ink [240, 240, 240] (what `paint_transport`
    // fills and draws with).
    let background = [24u8, 26, 32];
    let ink = [240u8, 240, 240];

    for (dpi, tag) in [(96u32, "96dpi"), (192u32, "192dpi")] {
        let scale = dpi as f32 / 96.0;
        // `side` = play-button height of a 600x30 logical bar at this dpi (22 px at 96, 44 at 192):
        // clamp bound for `size_in` and cell side of the `4 * side` strip.
        let side = {
            let layout = transport_layout(
                text_paint::scaled(600, scale),
                text_paint::scaled(30, scale),
                dpi,
                true,
                false,
            );
            layout.play.bottom - layout.play.top
        };

        let marks = ["play", "pause", "back", "on"];
        let width = side * marks.len() as i32;
        let mut strip = vec![0u8; (width * side * 4) as usize];
        for pixel in strip.as_chunks_mut::<4>().0 {
            pixel[0] = background[2];
            pixel[1] = background[1];
            pixel[2] = background[0];
            pixel[3] = 255;
        }

        for (cell, mark) in marks.into_iter().enumerate() {
            let center = cell as i32 * side + side / 2;
            let middle = side / 2;
            match mark {
                "play" => draw_play_glyph(
                    &mut strip,
                    width,
                    center,
                    middle,
                    size_in(scale, side, 9),
                    ink,
                ),
                "pause" => draw_pause_glyph(
                    &mut strip,
                    width,
                    center,
                    middle,
                    size_in(scale, side, 9),
                    ink,
                ),
                "back" => draw_track_step(
                    &mut strip,
                    width,
                    center,
                    middle,
                    size_in(scale, side, 12),
                    ink,
                    false,
                ),
                _ => draw_track_step(
                    &mut strip,
                    width,
                    center,
                    middle,
                    size_in(scale, side, 12),
                    ink,
                    true,
                ),
            }
        }

        let path = dir.join(format!("marks-{tag}.png"));
        write_png(path.clone(), &strip, width as u32, side as u32);
        println!("{}", path.display());

        if dpi == 96 {
            let (large, wide, tall) = zoom(&strip, width as u32, side as u32, 4);
            let path = dir.join(format!("marks-{tag}-x4.png"));
            write_png(path.clone(), &large, wide, tall);
            println!("{}", path.display());
        }
    }
}

/// CONTRACT: `clock_width` = GDI-measured text width + `scaled(1, scale)` (fallback
/// `estimated_clock_width` when 0) and clocks sit one `strip_gap(scale)` from the track. WHY: a
/// fixed-width box leaves a gap before the track or pushes the run off the strip padding.
#[test]
fn a_clock_is_given_the_room_of_its_own_digits() {
    for dpi in [96, 144, 192] {
        let scale = dpi as f32 / 96.0;
        let surface = DibSurface::create(320, 40).expect("a surface to measure on");
        let style = caption_style([255, 255, 255]);

        // Sample durations (None, 5 s, 65 s, 600 s, 3725 s, 7325 s -> "--:--", M:SS, H:MM:SS):
        // assert `measured <= room <= measured + scaled(3, scale)`; actual slack is `scaled(1)`.
        for seconds in [
            None,
            Some(5.0),
            Some(65.0),
            Some(600.0),
            Some(3_725.0),
            Some(7_325.0),
        ] {
            let room = clock_width(seconds, dpi);
            let measured = measure_text(&surface, &style, &clock_text(seconds), scale);
            assert!(
                room >= measured,
                "at dpi {dpi} {seconds:?} is written in {measured} columns and given {room}"
            );
            assert!(
                room <= measured + text_paint::scaled(3, scale),
                "at dpi {dpi} {seconds:?} is given {} columns for {measured} of ink",
                room
            );
        }

        // Track layout around the clock room at `scaled(800, scale)`: `elapsed.left ==
        // scaled(10, scale)`, `elapsed`/`total` == `clock`, `strip_gap(scale)` on both sides of track.
        for seconds in [Some(5.0), Some(7_325.0)] {
            let clock = clock_width(seconds, dpi);
            let width = text_paint::scaled(800, scale);
            let layout = BarShape {
                width,
                height: 30,
                dpi,
                interactive: false,
                animated: true,
                controllable: false,
                clock,
            }
            .layout();
            assert_eq!(layout.elapsed.right - layout.elapsed.left, clock);
            assert_eq!(layout.elapsed.left, text_paint::scaled(10, scale));
            assert_eq!(layout.elapsed.right + strip_gap(scale), layout.bar.left);
            assert_eq!(layout.total.right - layout.total.left, clock);
            assert_eq!(
                layout.bar.right + strip_gap(scale),
                layout.total.left,
                "the length is written against the track the same way"
            );
        }
    }
}

/// INVARIANT (`src/text/pin_chrome/transport.rs::transport_layout`): `animated` swaps the one
/// far-end slot — `fps == last` / zero-width `volume` on a picture that plays, `volume == last` /
/// zero-width `fps` otherwise; never both hit-testable.
#[test]
fn a_picture_that_plays_carries_one_control_at_the_far_end_and_never_two() {
    for (width, height) in [(320, 30), (600, 30), (600, 40), (1920, 48), (220, 26)] {
        for dpi in [96, 144, 192] {
            let picture = transport_layout(width, height, dpi, true, true);
            let film = transport_layout(width, height, dpi, true, false);

            // `picture.fps == film.volume` (same `last` square, right-aligned to `width - padding`).
            assert_eq!(
                picture.fps, film.volume,
                "at {width}x{height} dpi {dpi} the pace is not where the level was"
            );
            assert_eq!(
                picture.volume.left, picture.volume.right,
                "at {width}x{height} dpi {dpi} a picture that plays drew a level's button"
            );
            assert_eq!(
                film.fps.left, film.fps.right,
                "at {width}x{height} dpi {dpi} a film drew a pace's button"
            );
            assert!(
                picture.fps.left >= 0 && picture.fps.right <= width,
                "at {width}x{height} dpi {dpi} the pace's button is off the bar"
            );

            // No column of an animated bar resolves to `Volume` at top/middle/bottom row.
            for x in 0..width {
                for y in [0, height / 2, height - 1] {
                    assert_ne!(
                        transport_part_at(x, y, width, height, dpi, true, true),
                        Some(TransportPart::Volume),
                        "at {width}x{height} dpi {dpi} a column of a picture's bar is a level"
                    );
                }
            }
        }
    }
}

/// `transport_part_at` resolves the far-end square to `Fps` before `Play`/`Seek`; on a film bar
/// the same column is `Volume`, and `fps.left` is never `Seek`.
#[test]
fn the_fps_button_is_hit_where_it_is_drawn() {
    let layout = transport_layout(800, 30, 96, true, true);
    let middle = (layout.fps.left + layout.fps.right) / 2;

    assert_eq!(
        transport_part_at(middle, 15, 800, 30, 96, true, true),
        Some(TransportPart::Fps)
    );
    // Film bar: same column is `Volume` — one far-end control per bar.
    assert_eq!(
        transport_part_at(middle, 15, 800, 30, 96, true, false),
        Some(TransportPart::Volume),
        "a film's bar has a level where a picture's has a pace"
    );

    // `fps.left` resolves to `Fps`, not `Seek`: the seek band ends at `bar.right`.
    assert_ne!(
        transport_part_at(layout.fps.left, 15, 800, 30, 96, true, true),
        Some(TransportPart::Seek)
    );
}

/// CONTRACT (`src/text/pin_chrome/transport.rs::fps_at` / `fps_thumb_row`): groove bottom = 1 fps,
/// top = `max` (here `DEFAULT_ANIMATED_FPS_MAX`), linear between, rounded; off-groove clamps.
#[test]
fn the_pace_slider_reads_one_frame_a_second_up_to_the_ceiling() {
    let layout = transport_layout(800, 30, 96, true, true);
    let popup = fps_popup_from_button(
        RECT {
            top: layout.fps.top + 400,
            bottom: layout.fps.bottom + 400,
            ..layout.fps
        },
        800,
        96,
    );
    let track = popup.track;
    // Compile-time `DEFAULT_ANIMATED_FPS_MAX` (asserted 180; `src/config/config/defaults.rs`), not
    // the user's `AppConfig::animated_fps_max`; runtime ceiling is
    // `src/ui/preview_window/engine_render.rs::current_animated_fps_max`.
    let max = DEFAULT_ANIMATED_FPS_MAX;

    assert_eq!(max, 180, "the pace this app opens at is a setting");
    assert_eq!(fps_at(track.bottom, track, max), 1, "the bottom is one");
    assert_eq!(
        fps_at(track.top, track, max),
        max,
        "and the top is all of it"
    );
    let quarter = fps_at(track.bottom - (track.bottom - track.top) / 4, track, max);
    assert!(
        (43..=49).contains(&quarter),
        "a quarter of the way up is a quarter of the pace above one, and not all of it: {quarter}"
    );

    // Off-groove y clamps: `bottom + 500` -> 1, `top - 500` -> `max`.
    assert_eq!(fps_at(track.bottom + 500, track, max), 1);
    assert_eq!(fps_at(track.top - 500, track, max), max);

    // `fps_thumb_row`: 1 -> `track.bottom`, `max` -> `track.top`; `max / 2` strictly between.
    assert_eq!(fps_thumb_row(track, 1, max), track.bottom);
    assert_eq!(fps_thumb_row(track, max, max), track.top);
    assert!(fps_thumb_row(track, max / 2, max) < track.bottom);
    assert!(fps_thumb_row(track, max / 2, max) > track.top);

    // Panel/groove widths equal `volume_popup_from_button`'s (`VOLUME_PANEL_WIDTH`,
    // `VOLUME_TRACK_WIDTH` in `popup_from_button`); `fps_popup_text_rect` is `panel.left + 1 ..
    // panel.right - 1` and fits `measure_text("180")`.
    let volume = volume_popup_from_button(
        RECT {
            top: layout.fps.top + 400,
            bottom: layout.fps.bottom + 400,
            ..layout.fps
        },
        800,
        96,
    );
    assert_eq!(
        popup.panel.right - popup.panel.left,
        volume.panel.right - volume.panel.left,
        "the pace's panel is the level's panel across"
    );
    assert_eq!(
        popup.track.right - popup.track.left,
        volume.track.right - volume.track.left,
        "and the groove inside it is the level's own"
    );
    let text = fps_popup_text_rect(&popup, 96);
    assert!(
        text.right - text.left
            >= measure_text(
                &DibSurface::create(40, 20).expect("a surface to measure on"),
                &caption_style([255, 255, 255]),
                "180",
                1.0,
            ),
        "the room the pace is written in holds the figure the slider can be taken to"
    );
}

/// INVARIANT: pace panel box equals the volume panel's (top/width/height); only `track.top` is
/// lowered by `top_inset_extra` (`fps_popup_from_button`), so the groove is shorter — never
/// `< half` the panel (`track_span * 2 >= panel_span`). `fps_popup_text_rect` keeps two gaps:
/// `over = text.top - panel.top` in `1..=gap`, `under = track.top - text.bottom >= gap - 1`,
/// text height in `1..=cell.max(gap)`.
#[test]
fn the_pace_is_written_between_two_gaps_over_a_groove_of_the_levels_own_width() {
    let button = RECT {
        left: 600,
        top: 500,
        right: 622,
        bottom: 522,
    };

    for dpi in [96, 192] {
        let popup = fps_popup_from_button(button, 1200, dpi);
        let volume = volume_popup_from_button(button, 1200, dpi);
        let text = fps_popup_text_rect(&popup, dpi);
        let scale = dpi as f32 / 96.0;
        let gap = text_paint::scaled(FPS_PANEL_TEXT_GAP, scale).max(1);
        let cell = text_paint::scaled(
            text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
            scale,
        )
        .max(1);

        assert_eq!(
            popup.panel.right - popup.panel.left,
            volume.panel.right - volume.panel.left,
            "the pace's panel is the level's panel across at {dpi} dpi"
        );
        assert_eq!(
            popup.track.right - popup.track.left,
            volume.track.right - volume.track.left,
            "and its groove is the level's own"
        );
        assert_eq!(
            popup.panel.top, volume.panel.top,
            "the panel's own box is unmoved: only what is inside it is"
        );

        let over = text.top - popup.panel.top;
        assert!(
            over >= 1 && over <= gap,
            "the gap over the figures is a gap rather than an edge at {dpi} dpi: {over}"
        );
        let under = popup.track.top - text.bottom;
        assert!(
            under >= gap - 1,
            "and the gap under it is no less than the gap asked for at {dpi} dpi: {under}"
        );
        assert!(over > 0 && under > 0, "both gaps are there at {dpi} dpi");

        // Text height in `1..=cell.max(gap)` px, never zero.
        assert!(
            text.bottom - text.top <= cell.max(gap),
            "the figures are one line at {dpi} dpi"
        );
        assert!(text.bottom > text.top, "and a line is drawn at {dpi} dpi");

        let panel_span = popup.panel.bottom - popup.panel.top;
        let track_span = popup.track.bottom - popup.track.top;
        assert!(
            track_span * 2 >= panel_span,
            "the groove is never shorter than half its panel: {track_span} of {panel_span}"
        );
    }
}

/// CONTRACT for `src/text/pin_chrome/transport.rs::paint_fps_popup_text`: `ChromePalette::blue`
/// ink over flat `fps_panel_colour` (`palette.hover(0.06)`), only glyph pixels inside the text
/// rect change, and the panel alpha GDI zeroes is restored.
///
/// WHY: judged on the painted strip (`volume_popup_bounds`), because both faults are about what
/// is under the figure — a page-coloured background repaints the box; alpha 0 is a hole.
#[test]
fn the_pace_is_written_in_blue_with_no_panel_of_its_own_behind_it() {
    let shift = |rect: RECT, by: (i32, i32)| RECT {
        left: rect.left - by.0,
        top: rect.top - by.1,
        right: rect.right - by.0,
        bottom: rect.bottom - by.1,
    };
    let button = RECT {
        left: 600,
        top: 500,
        right: 622,
        bottom: 522,
    };
    let (width, height, text, strip_width, popup) = {
        let popup = fps_popup_from_button(button, 1200, 96);
        let bounds = volume_popup_bounds(&popup, 1200, 700);
        let by = (bounds.left, bounds.top);
        (
            bounds.right - bounds.left,
            bounds.bottom - bounds.top,
            shift(fps_popup_text_rect(&popup, 96), by),
            (bounds.right - bounds.left).max(1),
            VolumePopup {
                panel: shift(popup.panel, by),
                track: shift(popup.track, by),
            },
        )
    };

    // Paint panel strip bare vs with `paint_fps_popup_text`, to diff the text's pixel delta.
    let painted = |figures: bool| {
        let palette = ChromePalette {
            background: [24, 26, 32],
            foreground: [240, 240, 240],
            accent: [86, 182, 194],
            blue: [97, 175, 239],
            caption: [97, 175, 239],
            number: [209, 154, 102],
            value: [209, 154, 102],
            dark: true,
        };
        let surface = DibSurface::create(width as u32, height as u32)
            .expect("a strip to paint a pace's panel into");
        let len = (width.max(1) * height.max(1) * 4) as usize;
        {
            let pixels = unsafe { std::slice::from_raw_parts_mut(surface.bits(), len) };
            pixels.fill(0);
            paint_fps_popup(pixels, strip_width, &palette, &popup, 180, 180, false);
        }

        // Snapshot panel alpha over `text` before the text draw, for the restore check below.
        let under = alphas(surface.bits(), strip_width, text, height);
        if figures {
            paint_fps_popup_text(&surface, &palette, &popup, 180, 96);
        }
        let pixels = unsafe { std::slice::from_raw_parts(surface.bits(), len) }.to_vec();

        (pixels, under)
    };

    let (bare, _) = painted(false);
    let (page, under) = painted(true);

    // CONTRACT: `paint_fps_popup_text` changes only pixels inside `text`, and not all
    // (`0 < changed < room`): untouched pixels keep the panel's bytes (a page-coloured
    // background would change the whole text box).
    let box_ = |x: i32, y: i32| ((y * strip_width + x) * 4) as usize;
    let mut changed = 0;
    for y in 0..height {
        for x in 0..strip_width {
            let at = box_(x, y);
            if page[at..at + 3] == bare[at..at + 3] {
                continue;
            }
            assert!(
                x >= text.left && x < text.right && y >= text.top && y < text.bottom,
                "the run painted outside the room the pace is written in, at ({x}, {y})"
            );
            changed += 1;
        }
    }
    let room = ((text.right - text.left).max(0) * (text.bottom - text.top).max(0)) as usize;
    assert!(changed > 0, "the pace was not written at all");
    assert!(
        changed < room,
        "the run filled its box with a background of its own: {changed} of {room} pixels changed"
    );

    // Alpha restore: `paint_fps_popup_text` saves alpha over the measured `box_` and writes it
    // back after GDI left alpha 0; pre-text alpha over `text` must equal post-text alpha.
    assert_eq!(
        under,
        alphas(page.as_ptr(), strip_width, text, height),
        "the run hands the panel's own alpha back"
    );

    // Blue ink: max `B - R` over `text` > 60 (BGRA; [97, 175, 239] RGB -> 142 vs near-neutral panel).
    let bluest = (text.top.max(0)..text.bottom.min(height))
        .flat_map(|y| (text.left.max(0)..text.right.min(strip_width)).map(move |x| (x, y)))
        .map(|(x, y)| page[box_(x, y)..][..4].to_vec())
        .max_by_key(|pixel| i32::from(pixel[0]) - i32::from(pixel[2]))
        .expect("the room the pace is written in");
    assert!(
        i32::from(bluest[0]) - i32::from(bluest[2]) > 60,
        "the bluest pixel of the pace is not blue: {bluest:?}"
    );
}

/// Alpha bytes for `rect` (row-major) from a premultiplied BGRA strip. CONTRACT: clips `rect`
/// to `0..width` x `0..height`; stride `width`, alpha at +3, `width >= 1`.
fn alphas(bits: *const u8, width: i32, rect: RECT, height: i32) -> Vec<u8> {
    let pixels =
        unsafe { std::slice::from_raw_parts(bits, (width.max(1) * height.max(1) * 4) as usize) };
    let mut found = Vec::new();
    for y in rect.top.max(0)..rect.bottom.min(height) {
        for x in rect.left.max(0)..rect.right.min(width) {
            found.push(pixels[((y * width + x) * 4) as usize + 3]);
        }
    }
    found
}

/// CONTRACT (`src/text/pin_chrome/transport.rs::paint_frame_count`): frame count in
/// `palette.number` over the track's first columns while `TransportState::frames` is `Some`,
/// skipped when the thumb is inside the count's room. WHY: no spare room beside the clock.
#[test]
fn the_frames_under_a_hand_are_written_over_the_track_until_the_hand_lets_go() {
    let palette = ChromePalette {
        background: [24, 26, 32],
        foreground: [240, 240, 240],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let (width, height, dpi) = (600, 30, 96);
    let paint = |frames: Option<(usize, usize)>, position: f64| -> Vec<u8> {
        let surface = DibSurface::create(width as u32, height as u32).expect("a strip");
        let len = (width * height * 4) as usize;
        let state = TransportState {
            interactive: false,
            playing: true,
            position: Some(position),
            duration: Some(21.0),
            hovered: None,
            pressed: None,
            volume: 0,
            volume_open: false,
            animated: true,
            controllable: false,
            fps_open: false,
            frames,
        };
        unsafe {
            std::slice::from_raw_parts_mut(surface.bits(), len).fill(0);
        }
        paint_transport(&surface, &palette, &state, dpi);
        unsafe { std::slice::from_raw_parts(surface.bits(), len) }.to_vec()
    };
    let at = |x: i32, y: i32| ((y * width + x) * 4) as usize;
    let layout = BarShape {
        width,
        height,
        dpi,
        interactive: false,
        animated: true,
        controllable: false,
        clock: clock_width(Some(21.0), dpi),
    }
    .layout();
    let (left, right) = (layout.bar.left, layout.bar.right);

    let quiet = paint(None, 10.0);
    let dragging = paint(Some((212, 1021)), 10.0);

    // Count at `bar.left + scaled(6, scale)` in `palette.number`; scan first 60 px, ±6 per channel.
    let numbered = (0..height)
        .flat_map(|y| (left..(left + 60).min(right)).map(move |x| (x, y)))
        .any(|(x, y)| {
            let pixel = &dragging[at(x, y)..];
            // Opaque premultiplied BGRA strip; `palette.number` is RGB, compared reversed.
            let ink = [palette.number[2], palette.number[1], palette.number[0]];
            pixel[..3]
                .iter()
                .zip(ink.iter())
                .all(|(drawn, ink)| (*drawn as i32 - *ink as i32).abs() <= 6)
        });
    assert!(
        numbered,
        "the count of frames is not written over the track"
    );
    assert!(
        quiet != dragging,
        "the count is written whether or not a hand is on the track"
    );

    // position 0.0: thumb at `bar.left` is inside the count's room, so count is skipped.
    assert_eq!(
        paint(Some((1, 1021)), 0.0),
        paint(None, 0.0),
        "a count written under the thumb of the hand that is on it"
    );
}

/// `fps_popup_from_button` panel within `0..=width`, non-degenerate track; above its button
/// unless the floor pins `panel.top == 0` (see below).
#[test]
fn the_pace_popup_is_inside_the_window_and_floats_above_its_button() {
    for (width, height) in [(600, 30), (320, 30), (1920, 48)] {
        for dpi in [96, 144] {
            let layout = transport_layout(width, height, dpi, true, true);
            let button = RECT {
                top: layout.fps.top + height,
                bottom: layout.fps.bottom + height,
                ..layout.fps
            };
            let popup = fps_popup_from_button(button, width, dpi);

            assert!(popup.panel.left >= 0 && popup.panel.right <= width);
            // `bottom = (button.top - gap).max(panel_height)`: above the button unless the floor pins
            // `panel.top == 0` — with these fixtures (`button.top = fps.top + height <= 56` vs panel
            // height >= 98) only the floor branch is taken.
            assert!(
                popup.panel.bottom <= button.top || popup.panel.top == 0,
                "the panel covers the button that opened it"
            );
            assert!(popup.track.bottom > popup.track.top, "a groove to drag");
        }
    }
}

/// A picture that plays carries a button at its bar's start: this app's own hold
/// (`BarShape::controllable`), same box and `Play` hit-test as a film's button, same clock/track
/// layout. Mark is pause while playing (`pin_is_playing` = `!the_picture_is_paused()` for
/// animations). XREF: `src/text/pin_chrome/transport.rs::BarShape::controllable`,
/// `src/ui/preview_window/pin_playback.rs::the_picture_is_paused`.
#[test]
fn a_picture_that_plays_carries_a_button_at_the_start_of_its_bar() {
    let picture = picture_bar(600, 30, 96).layout();
    let film = transport_layout(600, 30, 96, true, false);

    assert_eq!(
        picture.play, film.play,
        "the button a picture carries is where a film's button is"
    );
    let centre = (picture.play.left + picture.play.right) / 2;
    assert_eq!(
        super::transport_part_at(picture_bar(600, 30, 96), centre, 15),
        Some(TransportPart::Play),
        "and it is the button a press on it finds"
    );

    // `picture.elapsed == film.elapsed` and `picture.bar == film.bar`: same button slot, same layout.
    assert_eq!(picture.elapsed, film.elapsed);
    assert_eq!(picture.bar, film.bar);

    // Read-out fixture: `button` false, `elapsed.left == scaled(10, 1.0)` == 10 (`0.96 + 0.04` is
    // unit scale), and the film play center resolves `None`.
    let read_only = a_bar(600, 30, 96, false, false).layout();
    assert_eq!(read_only.elapsed.left, text_paint::scaled(10, 0.96 + 0.04));
    assert_eq!(
        super::transport_part_at(a_bar(600, 30, 96, false, false), centre, 15),
        None
    );
}
