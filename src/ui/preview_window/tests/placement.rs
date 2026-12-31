use super::*;

/// Second work area `1000..2000` x `0..800`, disjoint from `bounds()` (`0..1000`), so a clamp
/// answer names which display it used.
fn the_second_display() -> ScreenBounds {
    ScreenBounds {
        left: 1000,
        top: 0,
        right: 2000,
        bottom: 800,
    }
}

/// Keep distance `clamp_pinned_box` leaves on a 96 DPI display:
/// `logical_px(TEST_DPI, PIN_KEEP_ON_SCREEN_PIXELS).max(8)` = 64 px (more than the 30 px caption
/// band, so the caption buttons stay reachable). `pin_geometry.rs::PIN_KEEP_ON_SCREEN_PIXELS`.
fn a_captions_worth() -> i32 {
    logical_px(TEST_DPI, PIN_KEEP_ON_SCREEN_PIXELS).max(8)
}

/// CONTRACT (`layout.rs::clamp_pinned_box`): at least `keep = logical_px(dpi,
/// PIN_KEEP_ON_SCREEN_PIXELS).max(8)` px (capped at the box's own width/height) of the box stays
/// inside the work area of the display its middle resolves to (`displays.rs::display_at`), and
/// only the position moves — width/height are preserved. Tested by injecting displays through
/// `RecordedDisplays` (`&dyn Displays`); `bounds()` is 0..1000 x 0..800 at `TEST_DPI` 96.
#[test]
fn a_locked_window_keeps_a_caption_on_the_display_it_is_kept_on() {
    let desk = RecordedDisplays::one_display(bounds(), TEST_DPI);
    let keep = a_captions_worth();

    // Past the right edge: left is pulled to bounds.right - keep (936); the 400x400 size is
    // unchanged (position only, never squeezed into the remaining room).
    let dragged_right = clamp_pinned_box((1000, 300, 1400, 700), TEST_DPI, &desk);
    assert_eq!(
        dragged_right.0,
        bounds().right - keep,
        "a window dragged past the right edge is pulled back to leave its caption on screen"
    );
    assert_eq!(
        (
            dragged_right.2 - dragged_right.0,
            dragged_right.3 - dragged_right.1
        ),
        (400, 400),
        "and it is moved, not resized: the size a hand pulled it to is the size it keeps"
    );

    // Wholly off the right: middle (1800, 500) resolves to the only display -> left = 1000 - 64.
    let dragged_away = clamp_pinned_box((1600, 300, 2000, 700), TEST_DPI, &desk);
    assert_eq!(
        dragged_away.0,
        bounds().right - keep,
        "a window dragged wholly off one display is put back on it"
    );
    assert_eq!(
        (
            dragged_away.2 - dragged_away.0,
            dragged_away.3 - dragged_away.1
        ),
        (400, 400),
        "at the size it was dragged to, which is what the pin's own bound is later read from"
    );

    // Bottom edge: top = bounds.bottom - keep (736), same rule as the right edge.
    let past_bottom = clamp_pinned_box((300, 780, 700, 1180), TEST_DPI, &desk);
    assert_eq!(
        past_bottom.1,
        bounds().bottom - keep,
        "and at the bottom, from the other direction"
    );

    // Top edge, `allow_past_top = true`: the box may sit above the work area, and
    // top >= bounds.top - height + keep leaves `keep` px of its bottom on screen.
    let past_top = clamp_pinned_box((300, -400, 700, 0), TEST_DPI, &desk);
    assert_eq!(
        past_top.1,
        bounds().top - 400 + keep,
        "a window dragged off the top keeps a caption's worth on screen"
    );
    let still_past_top = clamp_pinned_box(
        (300, bounds().top - 100, 700, bounds().top + 300),
        TEST_DPI,
        &desk,
    );
    assert_eq!(
        still_past_top.1,
        bounds().top - 100,
        "and one already past the top border stays where the hand put it"
    );

    let past_left = clamp_pinned_box((-400, 300, 0, 700), TEST_DPI, &desk);
    assert_eq!(
        past_left.2,
        bounds().left + keep,
        "and at the left, from the other direction"
    );
}

/// `clamp_pinned_box_by` anchors on the box's middle (`left + width/2`, `top + height/2`) via
/// `displays.rs::display_at` -> `Displays::nearest`, not its left edge: a box straddling two
/// displays has its left edge over the old one and its middle over the new one, so a left-edge
/// anchor would pull it back onto the wrong monitor. `RecordedDisplays::one_display(
/// the_second_display())` makes the anchor observable.
#[test]
fn a_locked_window_is_kept_on_the_display_its_middle_is_on() {
    let desk = RecordedDisplays::one_display(the_second_display(), TEST_DPI);

    // Left edge 900 is over the first display (not in `every`); middle (1100, 500) is over the
    // second -> anchor 1000..2000, box unchanged.
    let straddling = clamp_pinned_box((900, 300, 1300, 700), TEST_DPI, &desk);
    assert_eq!(
        straddling,
        (900, 300, 1300, 700),
        "a window the middle of which is on the second display is not moved at all, whatever \
             its left edge is over"
    );

    // `RecordedDisplays::points_asked_about` shows the exact point `nearest` was asked: the box
    // middle (500, 500).
    let fresh = RecordedDisplays::one_display(bounds(), TEST_DPI);
    clamp_pinned_box((300, 300, 700, 700), TEST_DPI, &fresh);
    assert_eq!(
        fresh.points_asked_about(),
        vec![(500, 500)],
        "the display is asked about the middle of the box rather than its corner"
    );
}

/// Keep distance is DPI-scaled: `logical_px(192, PIN_KEEP_ON_SCREEN_PIXELS).max(8)` = 128 px at
/// 200% vs 64 px at 100% (`logical_px` rounds `logical * dpi / 96`), so the same drag is clamped
/// to `bounds.right - 128`.
#[test]
fn the_room_a_caption_is_given_grows_with_the_display_it_is_measured_on() {
    let desk = RecordedDisplays::one_display(bounds(), 192);
    let clamped = clamp_pinned_box((1000, 300, 1400, 700), 192, &desk);

    assert_eq!(
        clamped.0,
        bounds().right - logical_px(192, PIN_KEEP_ON_SCREEN_PIXELS).max(8),
        "a 200% display keeps a 200% caption, which is the same size under a hand"
    );
}

/// Fallback path `displays.rs::display_at`: when `Displays::nearest` answers `None`,
/// `displays.primary()` is used (one display's work area, at `BASELINE_DPI`), not a union of all
/// displays. `RecordedDisplays::no_display_to_name` stands in that machine (`nearest` -> `None`,
/// `every` empty, `primary` -> `bounds()`).
#[test]
fn a_window_on_a_display_that_cannot_be_named_is_kept_on_the_primary_one() {
    // Same drag on both machines: `named` resolves the middle to `the_second_display()` and
    // leaves the box at (1000, 300, 1400, 700); `unnamed` falls back to `primary` = `bounds()` ->
    // left = bounds.right - keep (936).
    let dragged = (1000, 300, 1400, 700);
    let named = RecordedDisplays::one_display(the_second_display(), TEST_DPI);
    let unnamed = RecordedDisplays::no_display_to_name(bounds());
    assert_eq!(
        clamp_pinned_box(dragged, TEST_DPI, &named),
        dragged,
        "a machine that names the second display leaves the window where the hand put it"
    );
    assert_eq!(
        clamp_pinned_box(dragged, TEST_DPI, &unnamed).0,
        bounds().right - a_captions_worth(),
        "and one that cannot names the primary, whose own right edge is what it is kept \
             against — a rectangle covering one display, not the union of them"
    );
}

#[test]
fn leaves_a_placement_that_is_already_clear_of_the_text() {
    // Name (100..400) ends before the preview's left edge (420): `covers_text` false, layout
    // returned unchanged.
    let name = (100, 300, 400, 320);
    let placement = placed(layout(420, 300, 300, 300), (300, 300), name, None, bounds());

    assert_eq!((placement.pos_x, placement.pos_y), (420, 300));
}

#[test]
fn moves_a_preview_out_of_the_name_it_covers() {
    // Name band (100, 300, 400, 320) is 20 px tall; preview (120, 300, 300, 300) overlaps it.
    // Under (anchor 340) and past-right (420) both keep 300x300; under wins on step (40 vs 300),
    // while left/over shrink the preview. Gap = `logical_px(TEST_DPI, POINTER_STANDOFF_PIXELS)` = 20.
    let name = (100, 300, 400, 320);
    let placement = placed(layout(120, 300, 300, 300), (300, 300), name, None, bounds());

    assert_eq!((placement.pos_x, placement.pos_y), (120, 340));
    assert_eq!((placement.preview_w, placement.preview_h), (300, 300));
}

/// `AvoidRegion::column` (set for `AvoidMode::FilenameColumn` at `Avoid Filename Column` and
/// `AvoidMode::Details` at `Avoid Details` in a view that draws columns, `views.rs::
/// HoveredItem::avoid_box`) spans the whole work area vertically: every row draws text in it, so
/// an over/under step that keeps `pos_x` covers other rows. `avoiding_text` ranks
/// `(clear_of_cursor, clear_of_column, area, step)`, so among cursor-clear candidates a usable
/// side step (`pos_x` outside the column) beats over/under; a side step that would shrink below
/// `MIN_AVOID_ROOM_PIXELS` is skipped.
#[test]
fn steps_a_preview_off_a_column_to_the_side_and_not_under_the_row() {
    // The name region read as a column (`AvoidRegion::column`): same box, vertical span = whole
    // work area.
    let column = AvoidRegion::column((100, 300, 400, 320));

    // Same layout as `moves_a_preview_out_of_the_name_it_covers`: item-text avoidance would step
    // under to (120, 340); with the column, past-right (420, 300) wins on `clear_of_column`.
    let placement = placed_off(
        layout(120, 300, 300, 300),
        (300, 300),
        column,
        None,
        bounds(),
    );
    assert_eq!((placement.pos_x, placement.pos_y), (420, 300));
    assert_eq!((placement.preview_w, placement.preview_h), (300, 300));

    // Same for a preview starting lower (500): the side step (420, 500) beats over/under because
    // they share the column's x span and fail `clear_of_column`.
    let placement = placed_off(
        layout(120, 500, 300, 300),
        (300, 300),
        column,
        None,
        bounds(),
    );
    assert_eq!((placement.pos_x, placement.pos_y), (420, 500));
}

/// A preview horizontally clear of the column (`pos_x >= column.right`) does not overlap it:
/// `covers_text` is false and `avoiding_text` returns the input layout unchanged, whatever the
/// vertical position (500 or 0).
#[test]
fn leaves_a_placement_beside_a_column_where_it_is() {
    let column = AvoidRegion::column((100, 300, 400, 320));

    let below = placed_off(
        layout(420, 500, 300, 300),
        (300, 300),
        column,
        None,
        bounds(),
    );
    assert_eq!((below.pos_x, below.pos_y), (420, 500));

    let above = placed_off(layout(420, 0, 300, 300), (300, 300), column, None, bounds());
    assert_eq!((above.pos_x, above.pos_y), (420, 0));
}

/// When neither side is usable (both `room <= 0`), `avoiding_text` falls back to over/under,
/// anchored on the measured row's own top/bottom (`text_top - gap`, `text_bottom + gap`) even
/// though those spans cross the column's x range; under wins on area when it keeps its size.
#[test]
fn steps_a_preview_under_the_row_where_the_display_leaves_no_room_beside_a_column() {
    // Column spanning (0..1000): past-right (1020) and before-left (-20) have room 0; under lands
    // at (120, 340).
    let column = AvoidRegion::column((0, 300, 1000, 320));
    let placement = placed_off(
        layout(120, 300, 300, 300),
        (300, 300),
        column,
        None,
        bounds(),
    );

    assert_eq!((placement.pos_x, placement.pos_y), (120, 340));
    assert_eq!((placement.preview_w, placement.preview_h), (300, 300));
}

/// Mouse previews are dismissed when the cursor touches them unless a hold region covers it
/// (`layout.rs::Clearance::cursor` GOTCHA), so a way out containing the pointer blinks at the
/// hand. `avoiding_text` ranks
/// `clear_of_cursor` first: the tile fixture has the pointer on a thumbnail (500, 450) with the
/// label (400, 600, 700, 620) below it — over-the-label (420, 280) contains the pointer, so with
/// `cursor` set the preview takes before-the-label (80, 400) instead.
#[test]
fn keeps_a_placement_off_the_pointer_it_is_for() {
    let label = (400, 600, 700, 620);
    let thumbnail = (500, 450);

    // No cursor given: over (420, 280) ties before-left on area (300x300) and wins on step
    // (under shrinks to 180x180); its box (420..720, 280..580) contains the thumbnail (500, 450).
    let blind = placed(
        layout(420, 400, 300, 300),
        (300, 300),
        label,
        None,
        bounds(),
    );
    assert_eq!((blind.pos_x, blind.pos_y), (420, 280));
    assert!(
        box_holds(
            thumbnail.0,
            thumbnail.1,
            (
                blind.pos_x,
                blind.pos_y,
                blind.pos_x + blind.preview_w as i32,
                blind.pos_y + blind.preview_h as i32,
            ),
        ),
        "the step over the label is the thumbnail the pointer is on"
    );

    // With cursor (500, 450): over covers the cursor; before-left (80, 400, 380, 700) is
    // cursor-clear at 300x300 and wins, still clear of the label.
    let placement = placed(
        layout(420, 400, 300, 300),
        (300, 300),
        label,
        Some(thumbnail),
        bounds(),
    );
    assert_eq!((placement.pos_x, placement.pos_y), (80, 400));
    assert!(
        !box_holds(
            thumbnail.0,
            thumbnail.1,
            (
                placement.pos_x,
                placement.pos_y,
                placement.pos_x + placement.preview_w as i32,
                placement.pos_y + placement.preview_h as i32,
            ),
        ),
        "the preview is clear of the pointer"
    );
    assert!(
        placement.pos_x + placement.preview_w as i32 <= label.0,
        "and still clear of the label it was moved off"
    );
}

#[test]
fn takes_the_side_when_the_display_has_no_room_under_the_name() {
    // Same layout with work-area bottom 500: under room is 160 (160x160, area 25600), over 280
    // (280x280, 78400), past-right 580 (300x300, 90000) -> (420, 300).
    let name = (100, 300, 400, 320);
    let short = ScreenBounds {
        bottom: 500,
        ..bounds()
    };
    let placement = placed(layout(120, 300, 300, 300), (300, 300), name, None, short);

    assert_eq!((placement.pos_x, placement.pos_y), (420, 300));
    assert_eq!((placement.preview_w, placement.preview_h), (300, 300));
}

#[test]
fn resizes_a_preview_too_large_to_get_off_the_name() {
    // Media 1000x800 in a 1000x800 room, name (100, 300, 700, 320): every way out shrinks the
    // preview; the roomiest is under (max_width 1000, max_height 800 - 340 = 460), where
    // `scale_dimensions` at `Percent(100)` yields 575x460 at (0, 340) (pos_x keeps layout.pos_x).
    let name = (100, 300, 700, 320);
    let placement = placed(layout(0, 0, 1000, 800), (1000, 800), name, None, bounds());

    assert_eq!((placement.pos_x, placement.pos_y), (0, 340));
    assert_eq!((placement.preview_w, placement.preview_h), (575, 460));
    // Clear of the row: top 340 >= row bottom 320 + gap 20 (`logical_px(TEST_DPI,
    // POINTER_STANDOFF_PIXELS)`).
    assert!(placement.pos_y >= 320 + 20);
}

#[test]
fn leaves_a_preview_alone_when_every_way_out_is_a_sliver() {
    // Tight 400x180 display: every way out has room < MIN_AVOID_ROOM_PIXELS (64 logical px at 96
    // DPI: 20/20/60/60) and would shrink the 200x90 preview, so all are skipped and the input
    // (150, 80) stands.
    let name = (40, 80, 360, 100);
    let tight = ScreenBounds {
        left: 0,
        top: 0,
        right: 400,
        bottom: 180,
    };
    let placement = placed(layout(150, 80, 200, 90), (200, 90), name, None, tight);

    assert_eq!((placement.pos_x, placement.pos_y), (150, 80));
}

#[test]
fn keeps_the_preview_inside_the_display_it_moves_on() {
    // Narrow display (right 900): past-right (720..900 = 180 px) shrinks the 200x300 preview to
    // 180x270 (48600); under at (690, 340) keeps 200x300 (60000) and wins.
    let name = (100, 300, 700, 320);
    let narrow = ScreenBounds {
        right: 900,
        ..bounds()
    };
    let placement = placed(layout(690, 100, 200, 300), (200, 300), name, None, narrow);

    // 720 = name.right 700 + gap 20, and 720 + 200 = 920 > 900; 340 = name.bottom 320 + gap 20,
    // and 340 + 300 = 640 <= 800.
    assert_eq!((placement.pos_x, placement.pos_y), (690, 340));
}

/// `ScreenBounds::room` (`layout.rs`) = work area `(width, height)` in physical px, each `>= 1`:
/// the ceiling every placement's room is taken from, and the render room
/// `load_dispatch.rs::PendingLoad::room` gives an engine that must draw before the file is
/// measured. A zero-size work area answers `(1, 1)` because a zero box would ask an engine to
/// write nothing.
#[test]
fn a_display_room_is_the_whole_of_its_work_area() {
    assert_eq!(bounds().room(), (1000, 800));

    assert_eq!(
        ScreenBounds {
            left: 100,
            top: 40,
            right: 1800,
            bottom: 1040,
        }
        .room(),
        (1700, 1000),
        "the room is the work area whatever corner it is anchored at"
    );

    assert_eq!(
        ScreenBounds {
            left: 0,
            top: 0,
            right: 0,
            bottom: 0,
        }
        .room(),
        (1, 1),
        "a display with no room is asked for a pixel rather than for nothing"
    );
}

/// INVARIANT for every placed `PreviewLayout`: `preview_w/h <= max_width/max_height` (the room
/// the layout was given), `max_width/max_height <= ScreenBounds::room(bounds)`, and
/// `(pos_x, pos_y, pos_x + preview_w, pos_y + preview_h)` lies inside `bounds`.
fn assert_inside_the_display(layout: PreviewLayout, bounds: ScreenBounds) {
    assert!(
        layout.preview_w <= layout.max_width && layout.preview_h <= layout.max_height,
        "the preview takes {} by {} of the {} by {} it was given",
        layout.preview_w,
        layout.preview_h,
        layout.max_width,
        layout.max_height
    );

    // Every placement's room is taken out of the display (pointer side, quadrant, room past an
    // `Avoid` region), so `bounds.room()` bounds all of them — the box an engine gets when the
    // file cannot be measured first (`PendingLoad::room`); a smaller box would cap a developed
    // picture for good.
    let room = bounds.room();
    assert!(
        layout.max_width <= room.0 && layout.max_height <= room.1,
        "the room a layout was given, {} by {}, leaves the display's own room of {} by {}",
        layout.max_width,
        layout.max_height,
        room.0,
        room.1
    );

    assert!(
        layout.pos_x >= bounds.left
            && layout.pos_y >= bounds.top
            && layout.pos_x + layout.preview_w as i32 <= bounds.right
            && layout.pos_y + layout.preview_h as i32 <= bounds.bottom,
        "the preview at {},{} is {} by {}, which leaves the display of {} by {} at {},{}",
        layout.pos_x,
        layout.pos_y,
        layout.preview_w,
        layout.preview_h,
        bounds.right - bounds.left,
        bounds.bottom - bounds.top,
        bounds.left,
        bounds.top
    );
}

/// `(bounds, dpi)` pair: one display at one scale for the placement matrices.
type ScaledDisplay = (ScreenBounds, u32);

/// Matrix inputs: `displays` (bounds, dpi), `media` (orig width/height), `scales`.
struct PlacementCases {
    displays: Vec<ScaledDisplay>,
    media: [(u32, u32); 7],
    scales: [PreviewScale; 4],
}

/// Displays x media x scales the placement matrices run over. Displays: 1080p work area
/// (1920x1040), 4K (3840x2090), 4K as second display (1920..5760), portrait (1440x2500); each at
/// `TEST_DPI` 96, 144 (150%) and 192 (200%) because margins are DPI-scaled. Media: A4 page both
/// ways ((794, 1123), (1123, 794)), slide (1920x1080), spinner (36, 36), picture (100, 100),
/// 8000x120 and 120x8000. Scales: `FitToScreen`, `FitToScreenReduced(50)`, `Percent(100)`,
/// `Percent(400)`.
fn placement_cases() -> PlacementCases {
    let geometries = [
        ScreenBounds {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1040,
        },
        ScreenBounds {
            left: 0,
            top: 0,
            right: 3840,
            bottom: 2090,
        },
        ScreenBounds {
            left: 1920,
            top: 0,
            right: 5760,
            bottom: 2090,
        },
        ScreenBounds {
            left: 0,
            top: 0,
            right: 1440,
            bottom: 2500,
        },
    ];
    let media = [
        (794, 1123),
        (1123, 794),
        (1920, 1080),
        (36, 36),
        (100, 100),
        (8000, 120),
        (120, 8000),
    ];
    let scales = [
        PreviewScale::FitToScreen,
        PreviewScale::FitToScreenReduced(50),
        PreviewScale::Percent(100),
        PreviewScale::Percent(400),
    ];
    // Flatten `geometries x [96, 144, 192]` dpi into `(bounds, dpi)` cases: a placement at 150%
    // is not the same case as at 100%.
    let displays = geometries
        .iter()
        .flat_map(|bounds| [TEST_DPI, 144, 192].map(|dpi| (*bounds, dpi)))
        .collect();

    PlacementCases {
        displays,
        media,
        scales,
    }
}

/// INVARIANT: a mouse-hover preview never leaves the display it was planned for. Matrix: 12
/// `(bounds, dpi)` displays x 5 cursor points (4 corners + middle) x 7 media x 4 scales x 2
/// position modes (`follow_cursor`) x 5 `avoid` regions (none, item name, top row; each as
/// `AvoidRegion::text` and `AvoidRegion::column`) = 16,800 `compute_mouse_layout` calls, every
/// non-`None` layout checked by `assert_inside_the_display`. `at_the_pointer_corner` is set
/// only for the 36x36 spinner; `bypass_placement` is always false.
#[test]
fn places_every_hover_inside_its_display() {
    let PlacementCases {
        displays,
        media,
        scales,
    } = placement_cases();
    let mut placed = 0usize;

    for (bounds, dpi) in displays {
        let points = [
            (bounds.left, bounds.top),
            (bounds.right - 1, bounds.top),
            (bounds.left, bounds.bottom - 1),
            (bounds.right - 1, bounds.bottom - 1),
            (
                (bounds.left + bounds.right) / 2,
                (bounds.top + bounds.bottom) / 2,
            ),
        ];

        for (orig_width, orig_height) in media {
            for preview_scale in scales {
                for follow_cursor in [true, false] {
                    for (cursor_x, cursor_y) in points {
                        let regions = [
                            None,
                            // Item text under the pointer: name box 200x16 centred on the cursor.
                            Some(AvoidRegion::text((
                                cursor_x - 100,
                                cursor_y - 8,
                                cursor_x + 100,
                                cursor_y + 8,
                            ))),
                            // A row across the display's top 40 px: covers a preview placed above
                            // the middle.
                            Some(AvoidRegion::text((
                                bounds.left,
                                bounds.top,
                                bounds.right,
                                bounds.top + 40,
                            ))),
                            // Same two boxes as view columns (`AvoidRegion::column`;
                            // `Avoid Filename Column` / `Avoid Details`): vertical span is the whole
                            // work area, so placement keeps to the side.
                            Some(AvoidRegion::column((
                                cursor_x - 100,
                                cursor_y - 8,
                                cursor_x + 100,
                                cursor_y + 8,
                            ))),
                            Some(AvoidRegion::column((
                                bounds.left,
                                bounds.top,
                                bounds.right,
                                bounds.top + 40,
                            ))),
                        ];

                        for avoid in regions {
                            let placement = HoverPlacement {
                                orig_dims: (orig_width, orig_height),
                                avoid,
                                follow_cursor,
                                bypass_placement: false,
                                preview_scale,
                                // Only the 36x36 waiting spinner sets `at_the_pointer_corner`
                                // (returns before `avoiding_text`).
                                at_the_pointer_corner: (orig_width, orig_height) == (36, 36),
                            };

                            let layout =
                                compute_mouse_layout(cursor_x, cursor_y, placement, bounds, dpi);
                            let Some(layout) = layout else {
                                continue;
                            };

                            assert_inside_the_display(layout, bounds);
                            placed += 1;
                        }
                    }
                }
            }
        }
    }

    // Guard the matrix: at least 3000 of the 16,800 combinations must produce a layout.
    assert!(
        placed >= 3000,
        "{placed} of the matrix's layouts were placed, which is too few to have checked the rest"
    );
}

/// INVARIANT: same promise for keyboard hovers (`compute_keyboard_layout`, placed from the
/// focused item, not the pointer). Items: a full-width row at mid-height, a 120x120 box item, and
/// a full-width row 20 px past the top and another 20 px past the bottom (scrolled half off).
/// Matrix: 12 `(bounds, dpi)` displays x 4 items x 7 media x 4 scales x 2 `follow_cursor` x 3
/// `avoid` regions (none, name at left, whole row) x 2 `columns` = 16,128 calls; `columns` feeds
/// `row_shaped = columns && item_width >= item_height * 4`.
#[test]
fn places_every_keyboard_hover_inside_its_display() {
    let PlacementCases {
        displays,
        media,
        scales,
    } = placement_cases();
    let mut placed = 0usize;

    for (bounds, dpi) in displays {
        let items = [
            // Full-width row at the display's vertical middle (40 px tall).
            (
                bounds.left,
                (bounds.top + bounds.bottom) / 2,
                bounds.right,
                (bounds.top + bounds.bottom) / 2 + 40,
            ),
            // 120x120 box item at +100,+100 (icon-view shape; not row-shaped).
            (
                bounds.left + 100,
                bounds.top + 100,
                bounds.left + 220,
                bounds.top + 220,
            ),
            // Full-width row scrolled 20 px above the top (40 px tall: half off).
            (bounds.left, bounds.top - 20, bounds.right, bounds.top + 20),
            // Full-width row scrolled 20 px below the bottom.
            (
                bounds.left,
                bounds.bottom - 20,
                bounds.right,
                bounds.bottom + 20,
            ),
        ];

        for (item_left, item_top, item_right, item_bottom) in items {
            for (orig_width, orig_height) in media {
                for preview_scale in scales {
                    for follow_cursor in [true, false] {
                        let avoids = [
                            None,
                            // Drawn name box at the row's left end (item_left + 8 .. item_left + 220).
                            Some((
                                item_left + 8,
                                item_top + 8,
                                item_left + 220,
                                item_bottom - 8,
                            )),
                            // Whole-row avoid box (what `Avoid Details` measures).
                            Some((item_left, item_top, item_right, item_bottom)),
                        ];

                        // Both `columns` answers: `true` (`ItemText::columns`, text beside the
                        // name) makes wide items row-shaped so they anchor past `avoid.right` when
                        // it has a tail; `false` uses box/middle anchors.
                        for columns in [true, false] {
                            for avoid in avoids {
                                let Some(layout) = compute_keyboard_layout(
                                    KeyboardPlacement {
                                        item_rect: (item_left, item_top, item_right, item_bottom),
                                        avoid,
                                        columns,
                                        orig_dims: (orig_width, orig_height),
                                        follow_cursor,
                                        bypass_placement: false,
                                        preview_scale,
                                    },
                                    bounds,
                                    dpi,
                                ) else {
                                    continue;
                                };

                                assert_inside_the_display(layout, bounds);
                                placed += 1;
                            }
                        }
                    }
                }
            }
        }
    }

    // Guard the matrix: at least 2000 of the 16,128 combinations must produce a layout.
    assert!(
        placed >= 2000,
        "{placed} of the matrix's layouts were placed, which is too few to have checked the rest"
    );
}
