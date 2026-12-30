use super::super::menu::{
    MENU_MARKER_ROOM_PIXELS, MENU_PAD_PIXELS, MENU_PANEL_MIN_PIXELS, MENU_PANEL_RIGHT_ROOM_PIXELS,
    MENU_PANEL_WIDTH_PIXELS,
};
use super::*;

/// Three-row main-menu fixture: `Shuffle` check on, `Loop` check off, `Seek` door.
fn three_rows() -> Vec<MenuRow> {
    vec![
        MenuRow {
            disabled: false,
            label: "Shuffle".to_string(),
            mark: MenuMark::Check(true),
        },
        MenuRow {
            disabled: false,
            label: "Loop".to_string(),
            mark: MenuMark::Check(false),
        },
        MenuRow {
            disabled: false,
            label: "Seek".to_string(),
            mark: MenuMark::Door,
        },
    ]
}

/// Three-row fixture shaped like the pinned card's door group: `End of File` door,
/// `Shuffle` check, `Seek` door. Labels are fixture stand-ins; real
/// `src/ui/preview_window/pin_menu.rs::menu_rows` also emits rules and the
/// `Hover Seek` / `Pin Mode Seek` doors.
fn card_rows() -> Vec<MenuRow> {
    vec![
        MenuRow {
            disabled: false,
            label: "End of File".to_string(),
            mark: MenuMark::Door,
        },
        MenuRow {
            disabled: false,
            label: "Shuffle".to_string(),
            mark: MenuMark::Check(true),
        },
        MenuRow {
            disabled: false,
            label: "Seek".to_string(),
            mark: MenuMark::Door,
        },
    ]
}

/// Three-row fixture with `MenuMark::Door` rows at both ends (`Jump`, `Seek`) and an
/// answering `Check(true)` row between (`Shuffle`); only door rows draw the panel arrow.
fn two_doors() -> Vec<MenuRow> {
    vec![
        MenuRow {
            disabled: false,
            label: "Jump".to_string(),
            mark: MenuMark::Door,
        },
        MenuRow {
            disabled: false,
            label: "Shuffle".to_string(),
            mark: MenuMark::Check(true),
        },
        MenuRow {
            disabled: false,
            label: "Seek".to_string(),
            mark: MenuMark::Door,
        },
    ]
}

/// Window-relative click point shared by these tests: `(300, 40)`, leaving room
/// for a right-side flyout at the wide-window cases.
fn a_point() -> (i32, i32) {
    (300, 40)
}

/// `hang_row` for the fixtures' last entry (the `Seek` row in the three-row fixtures):
/// fixtures carry no separators, so band index and `answers` index coincide
/// (`src/text/pin_chrome/menu.rs::MenuRowBand`).
fn last_row(rows: &[MenuRow]) -> usize {
    rows.len() - 1
}

/// `menu_popup_from_point`: panel top-left = click point when the window has room,
/// rows inset from panel edges by `MENU_PAD_PIXELS`, panel clamped inside the window.
#[test]
fn the_menu_opens_at_the_point_the_click_landed() {
    let rows = three_rows();
    let popup = menu_popup_from_point((120, 40), 400, 300, 96, &rows);

    // Window has room at (120, 40), so the panel anchors at the click point.
    assert_eq!(
        (popup.panel.left, popup.panel.top),
        (120, 40),
        "the panel's top-left is the point the click landed"
    );

    assert!(popup.rows_top > popup.panel.top);
    let rows_bottom = popup.rows_top + rows.len() as i32 * popup.row_height;
    assert!(rows_bottom < popup.panel.bottom);

    assert!(popup.panel.right <= 400);
    assert!(popup.panel.bottom <= 300);
}

/// `MenuMark::Separator` band height = `(row_height / 2).max(1)` px
/// (`src/text/pin_chrome/menu.rs::menu_band_height`): three rows with a rule are a
/// two-row panel plus half a row, and `popup.rows` still counts the separator.
#[test]
fn a_rule_between_two_groups_of_rows_takes_half_a_row() {
    let ruled = vec![
        MenuRow {
            disabled: false,
            label: "Pause".to_string(),
            mark: MenuMark::None,
        },
        MenuRow {
            disabled: false,
            label: String::new(),
            mark: MenuMark::Separator,
        },
        MenuRow {
            disabled: false,
            label: "Seek".to_string(),
            mark: MenuMark::Door,
        },
    ];
    let plain = vec![
        MenuRow {
            disabled: false,
            label: "Pause".to_string(),
            mark: MenuMark::None,
        },
        MenuRow {
            disabled: false,
            label: "Seek".to_string(),
            mark: MenuMark::Door,
        },
    ];

    let popup = menu_popup_from_point(a_point(), 400, 300, 96, &ruled);
    let plain = menu_popup_from_point(a_point(), 400, 300, 96, &plain);

    assert_eq!(
        popup.panel.bottom - popup.panel.top,
        plain.panel.bottom - plain.panel.top + popup.row_height / 2,
        "the rule stands between the two groups, taking half a row of the panel"
    );
    assert_eq!(
        popup.bands[1].height,
        popup.row_height / 2,
        "and the rule's own band is that half"
    );
    assert_eq!(
        popup.rows, 3,
        "the panel still holds the rule among its rows"
    );
}

/// `menu_popup_from_point` clamps the anchor into the window: the narrow window puts
/// `panel.left == 0`, the right-edge point puts `panel.right == 400`, the short window
/// keeps `panel.bottom <= 120`; repeated at 144 DPI.
/// GOTCHA: a window narrower than `MENU_PANEL_MIN_PIXELS` clamps the panel to the
/// window width (`width.max(8)`), as the 60 px case does.
#[test]
fn a_menu_that_would_run_off_the_window_stays_inside_it() {
    let rows = three_rows();

    // 60 px window: narrower than the measured panel, so the panel clamps to it.
    let narrow = menu_popup_from_point((90, 0), 60, 300, 96, &rows);
    assert_eq!(
        narrow.panel.left, 0,
        "a narrow window holds the panel at its left"
    );
    assert!(narrow.panel.right <= 60);

    // Point past the right limit: panel is pulled back to panel.right == 400.
    let right = menu_popup_from_point((380, 0), 400, 300, 96, &rows);
    assert_eq!(
        right.panel.right, 400,
        "a panel that would run off the right is moved back to the edge"
    );

    // Short window, low point: panel is pulled up so panel.bottom <= 120.
    let short = menu_popup_from_point((10, 200), 400, 120, 96, &rows);
    assert!(
        short.panel.bottom <= 120,
        "the panel does not run off the bottom"
    );
    assert!(
        short.panel.top >= 0,
        "and it is still a panel of the window"
    );

    // Same holdings at 144 DPI (larger panel).
    let scaled = menu_popup_from_point((90, 200), 80, 120, 144, &rows);
    assert_eq!(
        scaled.panel.left, 0,
        "a narrow window holds the panel at its left at 144 DPI"
    );
    assert!(scaled.panel.right <= 80);
    assert!(
        scaled.panel.bottom <= 120,
        "and a short window holds the panel at its bottom"
    );
}

/// Panel width tracks the longest row: `longer_rows`'s longest label beats
/// `three_rows()`'s longest (`Shuffle`) and yields a wider panel at 96 DPI; doubling
/// the scale to 192 DPI roughly doubles the label room (`panel_width` minus scaled
/// marker_room + pad + right_room), asserted within 3/2..5/2 of the 96-DPI value
/// because hinted `measure_text` rounds.
#[test]
fn the_main_menu_is_only_as_wide_as_its_longest_row() {
    // Same three-row shape, first label far longer than any other row.
    let longer_rows = vec![
        MenuRow {
            disabled: false,
            label: "A Longer Choice Than Any Other".to_string(),
            mark: MenuMark::Check(true),
        },
        MenuRow {
            disabled: false,
            label: "Loop".to_string(),
            mark: MenuMark::Check(false),
        },
        MenuRow {
            disabled: false,
            label: "Seek".to_string(),
            mark: MenuMark::None,
        },
    ];

    let panel_width = |rows: &[MenuRow], dpi: u32| {
        let popup = menu_popup_from_point(a_point(), 620, 300, dpi, rows);
        popup.panel.right - popup.panel.left
    };

    // Same DPI: the longer label forces a wider panel.
    assert!(
        panel_width(&longer_rows, 96) > panel_width(&three_rows(), 96),
        "a longer row is a wider panel at the same scale"
    );

    // Label room = panel width minus scaled marker_room + pad + right_room.
    let text_room = |rows: &[MenuRow], dpi: u32| {
        let scale = dpi as f32 / 96.0;
        let held = text_paint::scaled(MENU_MARKER_ROOM_PIXELS as i32, scale)
            + text_paint::scaled(MENU_PAD_PIXELS as i32, scale)
            + text_paint::scaled(MENU_PANEL_RIGHT_ROOM_PIXELS as i32, scale);
        panel_width(rows, dpi) - held
    };
    let room_at_100 = text_room(&three_rows(), 96);
    let room_at_200 = text_room(&three_rows(), 192);
    assert!(
        room_at_200 > room_at_100 * 3 / 2 && room_at_200 < room_at_100 * 5 / 2,
        "double the scale roughly doubles the text room ({} to {})",
        room_at_100,
        room_at_200
    );
}

/// CONTRACT: `menu_main_panel_width` = max measured label (theme face,
/// `caption_style([0, 0, 0])` at dpi scale) + scaled `MENU_MARKER_ROOM_PIXELS` +
/// scaled `MENU_PAD_PIXELS` + scaled `MENU_PANEL_RIGHT_ROOM_PIXELS`, floored at
/// `MENU_PANEL_MIN_PIXELS` and clamped to `width.max(8)`.
/// (`src/text/pin_chrome/menu.rs::menu_main_panel_width_with`)
#[test]
fn the_main_menu_panel_is_the_longest_row_plus_the_marks_and_the_rooms() {
    let rows = three_rows();
    let popup = menu_popup_from_point(a_point(), 620, 300, 96, &rows);

    // Longest label measured like paint: theme face, dpi scale, throwaway 1x1 DIB.
    let surface = DibSurface::create(1, 1).expect("a surface");
    let style = caption_style([0, 0, 0]);
    let scale = 96f32 / 96.0;
    let longest = rows
        .iter()
        .map(|row| measure_text(&surface, &style, &row.label, scale))
        .max()
        .expect("the menu holds rows");
    let marker_room = text_paint::scaled(MENU_MARKER_ROOM_PIXELS as i32, scale);
    let pad = text_paint::scaled(MENU_PAD_PIXELS as i32, scale);
    let right_room = text_paint::scaled(MENU_PANEL_RIGHT_ROOM_PIXELS as i32, scale);

    assert_eq!(
        popup.panel.right - popup.panel.left,
        longest + marker_room + pad + right_room,
        "the panel is the longest row plus the marks' room, the pad and the right room"
    );
}

/// `MENU_PANEL_MIN_PIXELS` floor: one-character rows measure below `scaled(64)`
/// (96 DPI), so the panel is held at the floor and is wider than
/// label + marker_room + pad + right_room.
#[test]
fn a_menu_of_one_character_rows_does_not_collapse_below_the_floor() {
    let rows = vec![
        MenuRow {
            disabled: false,
            label: "I".to_string(),
            mark: MenuMark::Check(true),
        },
        MenuRow {
            disabled: false,
            label: "O".to_string(),
            mark: MenuMark::Check(false),
        },
        MenuRow {
            disabled: false,
            label: "S".to_string(),
            mark: MenuMark::None,
        },
    ];

    let popup = menu_popup_from_point(a_point(), 620, 300, 96, &rows);
    let scale = 96f32 / 96.0;
    let floor = text_paint::scaled(MENU_PANEL_MIN_PIXELS as i32, scale);
    let marker_room = text_paint::scaled(MENU_MARKER_ROOM_PIXELS as i32, scale);
    let pad = text_paint::scaled(MENU_PAD_PIXELS as i32, scale);
    let right_room = text_paint::scaled(MENU_PANEL_RIGHT_ROOM_PIXELS as i32, scale);

    assert!(
        popup.panel.right - popup.panel.left >= floor,
        "a menu of one-character rows does not collapse below the floor"
    );

    // Floor, not the labels, sets the width: panel > label + chrome.
    let surface = DibSurface::create(1, 1).expect("a surface");
    let style = caption_style([0, 0, 0]);
    let longest = rows
        .iter()
        .map(|row| measure_text(&surface, &style, &row.label, scale))
        .max()
        .expect("the menu holds rows");
    assert!(
        popup.panel.right - popup.panel.left > longest + marker_room + pad + right_room,
        "the floor held the panel open past what the rows ask for"
    );
}

/// Flyout panels are measured from their own rows, like the main menu's: longest
/// label + scaled marker_room + pad + right_room, floored and clamped
/// (`src/text/pin_chrome/menu.rs::menu_main_panel_width`). Panel width matches that
/// reference at 96 and 144 DPI, the longer fixture beats `four_choices()`, and
/// `four_choices()` stays under the fixed tier room `MENU_PANEL_WIDTH_PIXELS`
/// (150 logical px) that decides the arrow side.
#[test]
fn every_flyout_panel_is_measured_from_its_own_rows() {
    let menu_rows = three_rows();

    /// Reference width mirroring `src/text/pin_chrome/menu.rs::menu_main_panel_width`:
    /// max `measure_text` label + scaled marker_room + pad + right_room.
    fn measured_width(rows: &[MenuRow], dpi: u32) -> i32 {
        let scale = dpi as f32 / 96.0;
        let surface = DibSurface::create(1, 1).expect("a surface");
        let style = caption_style([0, 0, 0]);
        let longest = rows
            .iter()
            .map(|row| measure_text(&surface, &style, &row.label, scale))
            .max()
            .expect("the flyout holds rows");

        longest
            + text_paint::scaled(MENU_MARKER_ROOM_PIXELS as i32, scale)
            + text_paint::scaled(MENU_PAD_PIXELS as i32, scale)
            + text_paint::scaled(MENU_PANEL_RIGHT_ROOM_PIXELS as i32, scale)
    }

    for dpi in [96u32, 144] {
        for choices in [four_choices(), longer_flyout_rows()] {
            let menu = menu_popup_from_point(a_point(), 900, 300, dpi, &menu_rows);
            let placed =
                menu_flyout_from_menu(&menu, 900, 300, dpi, last_row(&menu_rows), &choices);

            assert_eq!(
                placed.popup.panel.right - placed.popup.panel.left,
                measured_width(&choices, dpi),
                "the flyout's panel is its own longest row plus the marks and the rooms, at {} DPI",
                dpi
            );
        }
    }

    // Flyout width follows its rows: longer labels give a wider panel at the same DPI.
    let width_of = |choices: &[MenuRow], dpi: u32| {
        let menu = menu_popup_from_point(a_point(), 900, 300, dpi, &menu_rows);
        let placed = menu_flyout_from_menu(&menu, 900, 300, dpi, last_row(&menu_rows), choices);
        placed.popup.panel.right - placed.popup.panel.left
    };
    assert!(
        width_of(&longer_flyout_rows(), 96) > width_of(&four_choices(), 96),
        "a longer row is a wider flyout panel at the same scale"
    );

    // INVARIANT: `four_choices()` panel width < scaled `MENU_PANEL_WIDTH_PIXELS`;
    // the tier sizes the side room from that fixed constant, never from measured rows.
    assert!(
        width_of(&four_choices(), 96) < text_paint::scaled(MENU_PANEL_WIDTH_PIXELS as i32, 1.0),
        "the flyout's own rows measure inside the fixed room the tier places them in"
    );
}

/// 100 px window at 96 DPI: both side rooms fall below the flyout floor, so
/// `src/text/pin_chrome/menu.rs::menu_flyout_tier` takes its split branch (menu
/// `[0, half]`, flyout `[width - half, width]`). `paint_menu_popup` keeps both panels
/// wholly inside the window-sized buffer: each panel's bottom pad pixel reads the
/// `palette.background` page colour (BGRA, reversed).
#[test]
fn both_panels_stay_painted_inside_a_window_narrower_than_they_are() {
    let (width, height) = (100i32, 300i32);
    let palette = ChromePalette {
        background: [30, 34, 42],
        foreground: [198, 202, 210],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");

    let menu_rows = three_rows();
    let flyout_rows = four_choices();
    let menu = menu_popup_from_point((50, 40), width, height, 96, &menu_rows);
    let placed =
        menu_flyout_from_menu(&menu, width, height, 96, last_row(&menu_rows), &flyout_rows);

    // Both panels inside the window: the split branch halves the window
    // (`half = ((width - gap) / 2).max(8).min(width.max(8))`).
    for panel in [placed.menu.panel, placed.popup.panel] {
        assert!(
            panel.left >= 0 && panel.right <= width,
            "a panel is inside the window's own sides"
        );
        assert!(
            panel.top >= 0 && panel.bottom <= height,
            "and inside its own top and bottom"
        );
    }

    // Paint into a window-sized buffer; a pixel in each panel's bottom pad
    // (clear of hairline, rows and marks) must be the panel page colour.
    let page = [
        palette.background[2],
        palette.background[1],
        palette.background[0],
    ];
    let mut buffer = vec![0u8; (width * height * 4) as usize];
    // Two px above the panel's bottom edge (`panel.bottom - 2`): inside the
    // bottom pad, clear of the hairline at the edge and of any row ink.
    let painted_inside = |buffer: &[u8], panel: RECT| {
        let middle = (panel.left + panel.right) / 2;
        let at = ((panel.bottom - 2) * width + middle) as usize * 4;
        buffer[at..at + 3] == page
    };

    paint_menu_popup(
        &mut buffer,
        width,
        &palette,
        &placed.menu,
        &menu_rows,
        None,
        &surface,
        1.0,
    );
    assert!(
        painted_inside(&buffer, placed.menu.panel),
        "the main menu is painted inside the window"
    );

    paint_menu_popup(
        &mut buffer,
        width,
        &palette,
        &placed.popup,
        &flyout_rows,
        None,
        &surface,
        1.0,
    );
    assert!(
        painted_inside(&buffer, placed.popup.panel),
        "the flyout is painted inside the window"
    );
}

/// CONTRACT: a `disabled` row draws label and mark in `palette.faded()` (never
/// `palette.foreground`) and gets no hover wash — painting with `Some(1)` over a
/// disabled row is byte-identical to `None`. Compared on whole buffers, not single
/// inks, because a faded row on a washed band would still read as interactive
/// (`src/text/pin_chrome/menu.rs::MenuRow::disabled`).
#[test]
fn a_row_the_window_is_not_offering_is_faded_and_washed_by_nothing() {
    let (width, height) = (240i32, 160i32);
    let palette = ChromePalette {
        background: [30, 34, 42],
        foreground: [198, 202, 210],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");

    // Two rows; the second is the disabled candidate and carries `Check(true)` so
    // the mark is checked to fade along with the label. No separator rows.
    let rows = |disabled: bool| {
        vec![
            MenuRow {
                disabled: false,
                label: "To Bubble".to_string(),
                mark: MenuMark::None,
            },
            MenuRow {
                disabled,
                label: "Detach Window".to_string(),
                mark: MenuMark::Check(true),
            },
        ]
    };
    let hovered_rows = rows(true);
    let menu = menu_popup_from_point((40, 30), width, height, 96, &hovered_rows);

    let painted = |rows: &[MenuRow], hover: Option<usize>| -> Vec<u8> {
        let mut buffer = vec![0u8; (width * height * 4) as usize];
        paint_menu_popup(
            &mut buffer,
            width,
            &palette,
            &menu,
            rows,
            hover,
            &surface,
            1.0,
        );
        buffer
    };

    // Distinct RGB colours in the second row's band. Buffer pixels are BGRA, so
    // RGB is read backwards as [b+2, b+1, b].
    let band = menu.bands[1];
    let colors = |buffer: &[u8]| -> Vec<[u8; 3]> {
        let mut seen: Vec<[u8; 3]> = Vec::new();
        for y in band.top..band.top + band.height {
            for x in menu.panel.left..menu.panel.right {
                let at = (y as usize * width as usize + x as usize) * 4;
                let pixel = [buffer[at + 2], buffer[at + 1], buffer[at]];
                if !seen.contains(&pixel) {
                    seen.push(pixel);
                }
            }
        }
        seen
    };

    // No hover: offered row draws `palette.foreground`; disabled row draws
    // `palette.faded()` and no `palette.foreground`.
    let resting = painted(&rows(false), None);
    let offered = colors(&painted(&rows(false), None));
    let given_up = colors(&painted(&rows(true), None));
    assert!(
        offered.contains(&palette.foreground),
        "a row that answers is drawn in the panel's own text"
    );
    assert!(
        given_up.contains(&palette.faded()),
        "and one that is not offered in the text given up toward the panel"
    );
    assert!(
        !given_up.contains(&palette.foreground),
        "with nothing of the ink a row that answers wears left on it"
    );

    // Hover on the offered row changes bytes (wash); hover on the disabled row
    // changes nothing.
    assert_ne!(
        painted(&rows(false), Some(1)),
        resting,
        "a hand on a row that answers is a wash under it"
    );
    assert_eq!(
        painted(&rows(true), Some(1)),
        painted(&rows(true), None),
        "and a hand on a row that is not one is nothing at all"
    );
    // Band still holds > 2 distinct colours, so the disabled row is drawn, not a hole.
    assert!(given_up.len() > 2, "the row is still drawn: {:?}", given_up);
}

/// Four seek-choice rows in `src/ui/preview_window/pin_menu.rs::SEEK_CHOICES`
/// order (Remember, From the Start, From the Middle, Random), `Random` carrying
/// the `Bullet` mark as the active choice; labels match `tray.audio_seek.*` in
/// `lang/en-US.json`.
fn four_choices() -> Vec<MenuRow> {
    vec![
        MenuRow {
            disabled: false,
            label: "Remember".to_string(),
            mark: MenuMark::None,
        },
        MenuRow {
            disabled: false,
            label: "From the Start".to_string(),
            mark: MenuMark::None,
        },
        MenuRow {
            disabled: false,
            label: "From the Middle".to_string(),
            mark: MenuMark::None,
        },
        MenuRow {
            disabled: false,
            label: "Random".to_string(),
            mark: MenuMark::Bullet,
        },
    ]
}

/// Three-row flyout fixture whose longest label (`A Choice Longer Than Any Other`)
/// beats `four_choices()`'s `From the Middle`, proving a flyout panel widens with
/// its rows instead of using the fixed `MENU_PANEL_WIDTH_PIXELS` room.
fn longer_flyout_rows() -> Vec<MenuRow> {
    vec![
        MenuRow {
            disabled: false,
            label: "Remember".to_string(),
            mark: MenuMark::None,
        },
        MenuRow {
            disabled: false,
            label: "A Choice Longer Than Any Other".to_string(),
            mark: MenuMark::None,
        },
        MenuRow {
            disabled: false,
            label: "Random".to_string(),
            mark: MenuMark::Bullet,
        },
    ]
}

/// Right-hung flyout: `popup.left == menu.right + gap`, top = Seek row band top
/// (index 2 = `rows_top + 2 * row_height`, no separators), `menu.arrow == Right`,
/// both panels inside the window. Checked at 96 DPI (widths 620, 700) and 144 DPI
/// (width 760); gap = `scaled(MENU_PANEL_GAP_PIXELS = 4)` -> 4 px at 96 DPI, 6 at 144.
#[test]
fn the_seek_flyout_hangs_right_of_the_menu_on_the_seek_row() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    // 96 DPI, two widths with room right of the menu; gap is 4 px at 96 DPI.
    for width in [620i32, 700i32] {
        let placed = menu_flyout_from_menu(
            &menu_popup_from_point(a_point(), width, 300, 96, &menu_rows),
            width,
            300,
            96,
            last_row(&menu_rows),
            &flyout_rows,
        );

        // Menu unmoved; flyout gap-right of menu and top-aligned with row 2.
        assert_eq!(
            (placed.menu.panel.left, placed.menu.panel.top),
            a_point(),
            "the menu stays where the point anchored it"
        );
        assert_eq!(
            placed.popup.panel.left,
            placed.menu.panel.right + 4,
            "the flyout sits right of the menu's own right edge"
        );
        assert_eq!(
            placed.popup.panel.top,
            placed.menu.rows_top + 2 * placed.menu.row_height,
            "the flyout is top-aligned with the Seek row"
        );
        assert_eq!(
            placed.menu.arrow,
            MenuArrow::Right,
            "the Seek row's arrow points at the flyout on its right"
        );

        for panel in [placed.menu.panel, placed.popup.panel] {
            assert!(panel.left >= 0, "the panel is not off the window's left");
            assert!(panel.right <= width, "nor off its right");
            assert!(panel.top >= 0, "nor off its top");
            assert!(panel.bottom <= 300, "nor off its bottom");
        }
    }

    // Same placement at 144 DPI: panels scale and the gap becomes 6 px.
    let placed = menu_flyout_from_menu(
        &menu_popup_from_point(a_point(), 760, 300, 144, &menu_rows),
        760,
        300,
        144,
        last_row(&menu_rows),
        &flyout_rows,
    );
    assert_eq!(placed.popup.panel.left, placed.menu.panel.right + 6);
    assert_eq!(
        placed.popup.panel.top,
        placed.menu.rows_top + 2 * placed.menu.row_height
    );
    assert_eq!(placed.menu.arrow, MenuArrow::Right);
    for panel in [placed.menu.panel, placed.popup.panel] {
        assert!(panel.left >= 0);
        assert!(panel.right <= 760);
        assert!(panel.top >= 0);
        assert!(panel.bottom <= 300);
    }
}

/// `hang_row` selects the band whose `answers` matches: row 0 aligns with band 0,
/// row 1 with band 1, last row with band 2 — never a fixed panel edge. Caller
/// computes it by row name via `row_of` in
/// `src/ui/preview_window/pin_menu.rs::pinned_menu_paint`.
#[test]
fn the_flyout_hangs_on_the_row_it_was_opened_from() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    let menu = menu_popup_from_point(a_point(), 900, 300, 96, &menu_rows);

    // Row 0: top == band 0 top, not band 1 top.
    let first = menu_flyout_from_menu(&menu, 900, 300, 96, 0, &flyout_rows);
    assert_eq!(
        first.popup.panel.top, menu.bands[0].top,
        "the Jump flyout hangs on the Jump row"
    );
    assert_ne!(
        first.popup.panel.top, menu.bands[1].top,
        "and not on the row below it"
    );

    // Row 1 and last row: top follows the opened row's band top.
    let last = menu_flyout_from_menu(&menu, 900, 300, 96, last_row(&menu_rows), &flyout_rows);
    let middle = menu_flyout_from_menu(&menu, 900, 300, 96, 1, &flyout_rows);
    assert_eq!(
        middle.popup.panel.top, menu.bands[1].top,
        "the flyout's top follows the row it was opened from"
    );
    assert_eq!(
        last.popup.panel.top, menu.bands[2].top,
        "the Seek flyout hangs on the Seek row"
    );
}

/// No right room: `src/text/pin_chrome/menu.rs::menu_flyout_tier` branches Left —
/// flyout sits at `popup.right == menu.left - gap` (gap 4 px at 96 DPI, 6 px at 144),
/// same row-2 top alignment, `menu.arrow == Left`, menu panel unchanged by the tier.
/// A flyout whose measured rows exceed the left side room is clamped to that room
/// and held at x = 0.
#[test]
fn the_seek_flyout_flips_left_where_it_does_not_fit_right() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    // Right side room < fixed tier room, left side room >= fixed room: flips Left.
    for (width, dpi, gap) in [(400i32, 96u32, 4i32), (500, 144, 6)] {
        let placed = menu_flyout_from_menu(
            &menu_popup_from_point(a_point(), width, 300, dpi, &menu_rows),
            width,
            300,
            dpi,
            last_row(&menu_rows),
            &flyout_rows,
        );

        assert_eq!(
            placed.menu.arrow,
            MenuArrow::Left,
            "the Seek row's arrow points at the flyout on its left"
        );
        assert_eq!(
            placed.popup.panel.right,
            placed.menu.panel.left - gap,
            "the flyout stands tight against the menu's own left edge, the same gap a flyout on its right stands off"
        );
        assert!(
            placed.popup.panel.right - placed.popup.panel.left
                < text_paint::scaled(MENU_PANEL_WIDTH_PIXELS as i32, dpi as f32 / 96.0),
            "and it is its own rows' width, narrower than the fixed room the tier answered in"
        );
        assert!(
            placed.popup.panel.right <= placed.menu.panel.left,
            "and it does not cover the menu"
        );
        assert_eq!(
            placed.popup.panel.top,
            placed.menu.rows_top + 2 * placed.menu.row_height,
            "the flipped flyout is top-aligned with the Seek row"
        );

        // Tier leaves the menu panel untouched; both panels stay inside the window.
        assert_eq!(
            placed.menu.panel,
            menu_popup_from_point(a_point(), width, 300, dpi, &menu_rows).panel,
            "the menu did not move"
        );
        for panel in [placed.menu.panel, placed.popup.panel] {
            assert!(panel.left >= 0, "a panel is off the window's left");
            assert!(panel.right <= width, "a panel is off the window's right");
            assert!(panel.top >= 0 && panel.bottom <= 300);
        }
    }

    // Longer flyout rows than the left side room at 250 px / 96 DPI: measured width
    // is clamped to that room and the panel is pushed to x = 0.
    let wide = menu_flyout_from_menu(
        &menu_popup_from_point(a_point(), 250, 300, 96, &menu_rows),
        250,
        300,
        96,
        last_row(&menu_rows),
        &longer_flyout_rows(),
    );
    assert_eq!(
        wide.menu.arrow,
        MenuArrow::Left,
        "the tier still sends the wide flyout left"
    );
    assert_eq!(
        wide.popup.panel.left, 0,
        "a flyout wider than the room beside the menu is held at the window's own left edge"
    );
    for panel in [wide.menu.panel, wide.popup.panel] {
        assert!(
            panel.left >= 0 && panel.right <= 250,
            "a panel is off the window"
        );
    }
}

/// `MenuPopup::arrow` comes from `menu_flyout_tier` even with the flyout down, so
/// every `MenuMark::Door` row (here `Seek`) shows the side its flyout will open on.
/// Covers all three tier shapes (Right fit, Left flip, Left narrowed) at 96 and
/// 144 DPI; panel placement stays inside the window.
/// (`src/text/pin_chrome/menu.rs::menu_flyout_tier`)
#[test]
fn the_seek_row_carries_its_arrow_while_the_flyout_is_down() {
    let rows = three_rows();

    // (width, height, dpi, expected arrow): Right fit, Left flip, Left narrowed;
    // repeated at 144 DPI where panels are larger.
    let placements = [
        (620i32, 300i32, 96u32, MenuArrow::Right), // fixed room fits right
        (400, 300, 96, MenuArrow::Left),           // flips left
        (180, 300, 96, MenuArrow::Left),           // narrowed left (right room 0)
        (760, 300, 144, MenuArrow::Right),         // fits right at 144 DPI
        (500, 300, 144, MenuArrow::Left),          // flips left at 144 DPI
        (250, 300, 144, MenuArrow::Left),          // narrowed left at 144 DPI
    ];

    for (width, height, dpi, arrow) in placements {
        let popup = menu_popup_from_point(a_point(), width, height, dpi, &rows);
        assert_eq!(
            popup.arrow, arrow,
            "the Seek row's arrow points the way its flyout opens, with the flyout down ({}x{} at {} DPI)",
            width, height, dpi
        );

        // Flyout-down placement only: anchor and panel clamped inside the
        // window; only the tier's split branch ever changes menu edges.
        assert!(popup.panel.left >= 0 && popup.panel.right <= width);
        assert!(popup.panel.top >= 0 && popup.panel.bottom <= height);
    }
}

/// INVARIANT: the arrow from `menu_popup_from_point` equals
/// `MenuFlyout::menu.arrow` from `menu_flyout_from_menu` (both call
/// `src/text/pin_chrome/menu.rs::menu_flyout_tier` on the same panel), and the
/// flyout lies on that side: `Right` => `popup.left >= menu.right`,
/// `Left` => `popup.right <= menu.left`.
#[test]
fn the_arrow_while_the_flyout_is_down_is_the_side_the_flyout_opens_on() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    let placements = [
        (620i32, 300i32, 96u32), // fits right
        (400, 300, 96),          // flips left
        (250, 300, 96),          // fits left
        (760, 300, 144),         // fits right at 144 DPI
        (500, 300, 144),         // flips left at 144 DPI
        (250, 300, 144),         // narrowed left at 144 DPI
    ];

    for (width, height, dpi) in placements {
        // Flyout-down placement and its arrow.
        let down = menu_popup_from_point(a_point(), width, height, dpi, &menu_rows);
        assert_ne!(
            down.arrow,
            MenuArrow::None,
            "the Seek row carries an arrow while the menu is up ({}x{} at {} DPI)",
            width,
            height,
            dpi
        );

        // Flyout-up placement from the same down panel.
        let placed = menu_flyout_from_menu(
            &down,
            width,
            height,
            dpi,
            last_row(&menu_rows),
            &flyout_rows,
        );

        assert_eq!(
            placed.menu.arrow, down.arrow,
            "the arrow does not move when the flyout comes up ({}x{} at {} DPI)",
            width, height, dpi
        );

        // Flyout must be on the arrow's side of the menu.
        match down.arrow {
            MenuArrow::Right => assert!(
                placed.popup.panel.left >= placed.menu.panel.right,
                "the flyout opens right of the menu, the arrow's side ({}x{} at {} DPI)",
                width,
                height,
                dpi
            ),
            MenuArrow::Left => assert!(
                placed.popup.panel.right <= placed.menu.panel.left,
                "the flyout opens left of the menu, the arrow's side ({}x{} at {} DPI)",
                width,
                height,
                dpi
            ),
            MenuArrow::None => {
                unreachable!("the Seek row always carries an arrow while the menu is up")
            }
        }
    }
}

/// Narrowed and short windows: when neither side holds the fixed tier room but one
/// holds `MENU_PANEL_MIN_PIXELS` (floor), the flyout is narrowed into the wider side
/// room (`Left` here) and the menu panel stays as anchored. A short window clamps
/// the flyout's top to `height - flyout_height`, holding its bottom at the window
/// edge. Checked at 96 and 144 DPI.
#[test]
fn both_panels_stay_inside_the_window_at_every_width() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    // 200 px / 96 DPI: right room 0, left room above floor but under fixed
    // room -> tier narrows the flyout into the left room; menu stays anchored.
    let split = menu_flyout_from_menu(
        &menu_popup_from_point(a_point(), 200, 300, 96, &menu_rows),
        200,
        300,
        96,
        last_row(&menu_rows),
        &flyout_rows,
    );
    assert_eq!(
        split.menu.panel,
        menu_popup_from_point(a_point(), 200, 300, 96, &menu_rows).panel,
        "the menu stays where the point anchored it, at its own width"
    );
    assert_eq!(
        split.menu.arrow,
        MenuArrow::Left,
        "the arrows point at the flyout"
    );
    assert_eq!(
        split.popup.panel.left, 0,
        "the flyout is held at the window's own left edge"
    );
    assert!(
        split.popup.panel.right < split.menu.panel.left,
        "and it is narrowed into the room beside the menu, not over it"
    );

    // Same at 144 DPI (250 px window).
    let split = menu_flyout_from_menu(
        &menu_popup_from_point(a_point(), 250, 300, 144, &menu_rows),
        250,
        300,
        144,
        last_row(&menu_rows),
        &flyout_rows,
    );
    assert_eq!(
        split.menu.panel,
        menu_popup_from_point(a_point(), 250, 300, 144, &menu_rows).panel,
        "the menu stays where the point anchored it at the larger scale too"
    );
    assert_eq!(split.menu.arrow, MenuArrow::Left);
    assert_eq!(split.popup.panel.left, 0);
    assert!(split.popup.panel.right < split.menu.panel.left);
    assert!(split.popup.panel.right > 0, "the flyout still holds rows");

    // Short window (600x120): hang top is pulled up so popup.bottom == 120,
    // above the Seek row top; menu still fits.
    let short = menu_flyout_from_menu(
        &menu_popup_from_point(a_point(), 600, 120, 96, &menu_rows),
        600,
        120,
        96,
        last_row(&menu_rows),
        &flyout_rows,
    );
    assert_eq!(
        short.popup.panel.bottom, 120,
        "a short window holds the flyout at its bottom"
    );
    assert!(
        short.popup.panel.top < short.menu.rows_top + 2 * short.menu.row_height,
        "the flyout is moved up from the Seek row to stay inside"
    );
    assert!(short.popup.panel.top >= 0);
    assert!(
        short.menu.panel.bottom <= 120,
        "and the menu is still inside the short window"
    );
}

/// INVARIANT: while the flyout is up, flyout and menu panels never overlap
/// (`flyout.left >= menu.right || flyout.right <= menu.left`), every menu row band
/// lies inside the window, and the flyout is inside the window too. Covers Right fit
/// and Left (fits-left and narrowed-left) at 96 and 144 DPI.
#[test]
fn every_menu_row_stays_visible_and_uncovered_while_the_flyout_is_up() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    let placements = [
        (620i32, 300i32, 96u32), // fits right
        (400, 300, 96),          // flips left
        (250, 300, 96),          // fits left
        (500, 300, 144),         // flips left at 144 DPI
        (250, 300, 144),         // narrowed left at 144 DPI
    ];

    for (width, height, dpi) in placements {
        let placed = menu_flyout_from_menu(
            &menu_popup_from_point(a_point(), width, height, dpi, &menu_rows),
            width,
            height,
            dpi,
            last_row(&menu_rows),
            &flyout_rows,
        );
        let menu = placed.menu;
        let flyout = placed.popup;

        // Flyout panel lies wholly to one side of the menu panel
        // (`src/text/pin_chrome/menu.rs::menu_flyout_from_menu`).
        assert!(
            flyout.panel.left >= menu.panel.right || flyout.panel.right <= menu.panel.left,
            "the flyout does not cover the menu ({}x{} at {} DPI)",
            width,
            height,
            dpi
        );

        // Every menu row band is inside the window.
        let rows_bottom = menu.rows_top + menu.rows * menu.row_height;
        assert!(
            menu.rows_top >= 0 && rows_bottom <= height,
            "the menu's rows are inside the window ({}x{} at {} DPI)",
            width,
            height,
            dpi
        );
        assert!(menu.panel.left >= 0 && menu.panel.right <= width);
        for index in 0..menu.rows {
            let row_top = menu.rows_top + index * menu.row_height;
            assert!(
                row_top >= 0 && row_top + menu.row_height <= height,
                "menu row {index} is inside the window ({}x{} at {} DPI)",
                width,
                height,
                dpi
            );
        }

        // Flyout panel is inside the window too.
        assert!(flyout.panel.left >= 0 && flyout.panel.right <= width);
        assert!(flyout.panel.top >= 0 && flyout.panel.bottom <= height);
    }
}

/// Mid-card click (376x220 at 144 DPI, point `(width / 2, 40)`): neither side
/// room reaches the fixed tier room, so the tier narrows Left (left room >= floor);
/// the menu stays at the click point at its measured width (< `width / 2`), the
/// flyout sits left at its own measured width without widening, `arrow == Left`,
/// both panels inside the window.
#[test]
fn a_menu_opened_at_the_middle_of_a_card_stays_where_the_click_put_it() {
    let menu_rows = card_rows();
    let flyout_rows = four_choices();

    // Pinned-card window width at 144 DPI: holds the measured menu panel but
    // leaves neither side the fixed tier room
    // (`src/text/pin_chrome/menu.rs::menu_flyout_tier`).
    let (width, height, dpi) = (376i32, 220i32, 144u32);
    let point = (width / 2, 40);

    let menu = menu_popup_from_point(point, width, height, dpi, &menu_rows);
    let placed = menu_flyout_from_menu(
        &menu,
        width,
        height,
        dpi,
        last_row(&menu_rows),
        &flyout_rows,
    );

    /// Reference width mirroring `src/text/pin_chrome/menu.rs::menu_main_panel_width`:
    /// max `measure_text` label + scaled marker_room + pad + right_room.
    fn measured_width(rows: &[MenuRow], dpi: u32) -> i32 {
        let scale = dpi as f32 / 96.0;
        let surface = DibSurface::create(1, 1).expect("a surface");
        let style = caption_style([0, 0, 0]);
        let longest = rows
            .iter()
            .map(|row| measure_text(&surface, &style, &row.label, scale))
            .max()
            .expect("the panel holds rows");

        longest
            + text_paint::scaled(MENU_MARKER_ROOM_PIXELS as i32, scale)
            + text_paint::scaled(MENU_PAD_PIXELS as i32, scale)
            + text_paint::scaled(MENU_PANEL_RIGHT_ROOM_PIXELS as i32, scale)
    }

    // Menu unmoved at click point, at its measured width (not `width / 2`).
    assert_eq!(
        (placed.menu.panel.left, placed.menu.panel.top),
        point,
        "the menu stays at the point the click landed"
    );
    assert_eq!(
        placed.menu.panel.right - placed.menu.panel.left,
        measured_width(&menu_rows, dpi),
        "and it is as wide as its own rows ask for, not half the window"
    );
    assert!(
        measured_width(&menu_rows, dpi) < width / 2,
        "the rows' own width is less than the half the window would hold it to"
    );

    // Flyout left of menu at its own measured width; does not cover the menu.
    assert_eq!(
        placed.popup.panel.right - placed.popup.panel.left,
        measured_width(&flyout_rows, dpi),
        "the flyout is as wide as its own rows ask for"
    );
    assert!(
        placed.popup.panel.right <= placed.menu.panel.left,
        "the flyout is left of the menu, where the room is"
    );
    assert_eq!(placed.menu.arrow, MenuArrow::Left, "the arrows point at it");

    for panel in [placed.menu.panel, placed.popup.panel] {
        assert!(panel.left >= 0, "a panel is off the window's left");
        assert!(panel.right <= width, "a panel is off the window's right");
        assert!(
            panel.top >= 0 && panel.bottom <= height,
            "or off its top or bottom"
        );
    }
}

/// `src/text/pin_chrome/menu.rs::menu_flyout_tier` split branch: both side rooms
/// fall below `scaled(MENU_PANEL_MIN_PIXELS)` (64 px at 96 DPI), so the menu panel
/// becomes `[0, half]` and the flyout `[width - half, width]` with
/// `half = ((width - gap) / 2).max(8).min(width.max(8))`, arrow `Right`; neither
/// panel is narrower than the floor.
#[test]
fn a_window_that_leaves_no_room_for_a_flyout_splits_the_two_panels() {
    let menu_rows = card_rows();
    let flyout_rows = four_choices();

    // 160 px window, midpoint click, 96 DPI: placement leaves both side rooms
    // under the 64 px floor (asserted below), forcing the split branch.
    let (width, height, dpi) = (160i32, 300i32, 96u32);
    let point = (80, 40);
    let gap = 4;
    let floor = text_paint::scaled(MENU_PANEL_MIN_PIXELS as i32, 1.0);

    let menu = menu_popup_from_point(point, width, height, dpi, &menu_rows);
    let placed = menu_flyout_from_menu(
        &menu,
        width,
        height,
        dpi,
        last_row(&menu_rows),
        &flyout_rows,
    );

    assert!(
        menu.panel.left.saturating_sub(gap) < floor
            && width.saturating_sub(menu.panel.right + gap) < floor,
        "the window leaves no side room for a flyout a hand can read"
    );

    // Split: menu `[0, half]`, flyout `[width - half, width]`.
    assert_eq!(
        placed.menu.panel.left, 0,
        "the menu is held at the window's own left edge"
    );
    assert!(placed.popup.panel.left >= placed.menu.panel.right);
    assert_eq!(
        placed.popup.panel.right, width,
        "and the flyout at its right"
    );
    assert_eq!(
        placed.menu.arrow,
        MenuArrow::Right,
        "the arrows point at it"
    );

    // Both panels inside the window and at least `floor` wide.
    for panel in [placed.menu.panel, placed.popup.panel] {
        assert!(
            panel.left >= 0 && panel.right <= width,
            "a panel is off the window"
        );
        assert!(
            panel.right - panel.left >= floor,
            "and neither is narrower than a panel a hand can read"
        );
    }
}

/// CONTRACT: `menu_row_at` (`src/text/pin_chrome/menu.rs::menu_row_at`) hits iff
/// `x in [panel.left, panel.right)` and `y in band.top..band.top + band.height`;
/// pads above/below the bands and anything outside the panel return `None`.
#[test]
fn a_point_is_a_row_only_inside_the_rows() {
    let popup = menu_popup_from_point(a_point(), 400, 300, 96, &three_rows());

    let middle_x = (popup.panel.left + popup.panel.right) / 2;
    let row_middle = |index: i32| popup.rows_top + index * popup.row_height + popup.row_height / 2;

    assert_eq!(menu_row_at(&popup, middle_x, row_middle(0)), Some(0));
    assert_eq!(menu_row_at(&popup, middle_x, row_middle(1)), Some(1));
    assert_eq!(menu_row_at(&popup, middle_x, row_middle(2)), Some(2));
    // Last row's bottom pixel (exclusive band end - 1) is still the last row.
    assert_eq!(
        menu_row_at(&popup, middle_x, popup.rows_top + 3 * popup.row_height - 1),
        Some(2)
    );

    // Pads above and below the rows.
    assert_eq!(menu_row_at(&popup, middle_x, popup.rows_top - 1), None);
    assert_eq!(
        menu_row_at(&popup, middle_x, popup.rows_top + 3 * popup.row_height),
        None
    );
    // Outside the panel edges.
    assert_eq!(
        menu_row_at(&popup, popup.panel.left - 1, row_middle(0)),
        None
    );
    assert_eq!(menu_row_at(&popup, popup.panel.right, row_middle(0)), None);
    assert_eq!(menu_row_at(&popup, middle_x, popup.panel.top - 1), None);
    assert_eq!(menu_row_at(&popup, middle_x, popup.panel.bottom), None);
}

/// Marker-column art (`src/text/pin_chrome/menu.rs::paint_menu_popup_at`):
/// `Check(true)` = check arms only (no box), `Check(false)` = nothing, `Bullet` =
/// radius-2.5 disc, `None` = nothing. Scan window is the marker column
/// `panel.left + 1 .. panel.left + 22` at 96 DPI (1 px hairline skip .. pad 6 +
/// marker_room 16), counting pixels that are neither page nor backdrop.
#[test]
fn a_check_row_carries_a_check_alone_and_a_choice_its_disc() {
    let (width, height) = (400i32, 300i32);

    // Backdrop: flat colour unlike any theme page/ink, to separate drawn pixels.
    let backdrop = [90u8, 60, 30];
    let mut buffer = vec![0u8; (width * height * 4) as usize];
    for pixel in buffer.as_chunks_mut::<4>().0 {
        pixel[0] = backdrop[0];
        pixel[1] = backdrop[1];
        pixel[2] = backdrop[2];
        pixel[3] = 255;
    }

    let palette = ChromePalette {
        background: [30, 34, 42],
        foreground: [198, 202, 210],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");
    let rows = vec![
        MenuRow {
            disabled: false,
            label: "Shuffle".to_string(),
            mark: MenuMark::Check(true),
        },
        MenuRow {
            disabled: false,
            label: "Loop".to_string(),
            mark: MenuMark::Check(false),
        },
        MenuRow {
            disabled: false,
            label: "Seek".to_string(),
            mark: MenuMark::None,
        },
        MenuRow {
            disabled: false,
            label: "From the Start".to_string(),
            mark: MenuMark::Bullet,
        },
    ];
    let popup = menu_popup_from_point(a_point(), width, height, 96, &rows);
    paint_menu_popup(
        &mut buffer,
        width,
        &palette,
        &popup,
        &rows,
        None,
        &surface,
        1.0,
    );

    // Marker column x-range: pad 6 + marker_room 16 puts marks in
    // [panel.left + 6, panel.left + 22); +1 skips the 1 px hairline, +22 stops
    // at the label start (`label_left`).
    let marks = popup.panel.left + 1..popup.panel.left + 22;

    /// Pixels in the band whose BGRA colour is neither `page` nor `behind`.
    fn ink_of(
        buffer: &[u8],
        width: i32,
        rows: std::ops::Range<i32>,
        columns: std::ops::Range<i32>,
        page: [u8; 3],
        behind: [u8; 3],
    ) -> Vec<(i32, i32)> {
        let mut ink = Vec::new();
        for y in rows {
            for x in columns.clone() {
                let at = ((y * width + x) as usize) * 4;
                if buffer[at..at + 3] != page && buffer[at..at + 3] != behind {
                    ink.push((x, y));
                }
            }
        }
        ink
    }

    let page = [
        palette.background[2],
        palette.background[1],
        palette.background[0],
    ];
    let behind = [backdrop[2], backdrop[1], backdrop[0]];
    let row_ink = |index: usize| {
        let top = popup.rows_top + index as i32 * popup.row_height;
        ink_of(
            &buffer,
            width,
            top..top + popup.row_height,
            marks.clone(),
            page,
            behind,
        )
    };

    // Expected mark centre: (panel.left + pad 6 + marker_room / 2 = panel.left + 14,
    // band mid + 0.5), mirroring paint (`src/text/pin_chrome/menu.rs::paint_menu_popup_at`).
    let centre = |index: usize| {
        (
            popup.panel.left as f32 + 6.0 + 8.0,
            popup.rows_top as f32
                + index as f32 * popup.row_height as f32
                + popup.row_height as f32 / 2.0
                + 0.5,
        )
    };
    let near_to = |ink: &[(i32, i32)], at: (f32, f32), within: f32| {
        ink.iter().all(|&(x, y)| {
            let dx = x as f32 + 0.5 - at.0;
            let dy = y as f32 + 0.5 - at.1;
            (dx * dx + dy * dy).sqrt() <= within
        })
    };

    // Check(true): ink within 5 px of centre (two 3 px arms from
    // `src/text/pin_chrome/menu.rs::paint_menu_check`, 9 px side / 3), no box.
    let checked = row_ink(0);
    assert!(!checked.is_empty(), "a checked row carries its check");
    assert!(
        near_to(&checked, centre(0), 5.0),
        "the check alone stands in the room, with no box around it"
    );
    // Ink exists left and right of centre x (check, not dot).
    assert!(
        checked.iter().any(|&(x, _)| (x as f32 + 0.5) < centre(0).0)
            && checked.iter().any(|&(x, _)| (x as f32 + 0.5) > centre(0).0),
        "the check reaches across its own middle"
    );

    // Check(false): marker column empty.
    assert!(
        row_ink(1).is_empty(),
        "a setting that is off carries nothing at all"
    );

    // MenuMark::None: marker column empty.
    assert!(row_ink(2).is_empty(), "the Seek row carries no mark");

    // Bullet: disc ink within 4 px of centre.
    let bullet = row_ink(3);
    assert!(!bullet.is_empty(), "a choice in force carries its disc");
    assert!(
        near_to(&bullet, centre(3), 4.0),
        "the mark of a choice is a disc, held near the centre"
    );
}

/// Hover wash: only the hovered non-disabled row's band is filled with
/// `palette.hover(MENU_ROW_HOVER)` (`src/text/pin_chrome/menu.rs::MENU_ROW_HOVER`,
/// lift 0.10); every other row stays the page colour (`palette.hover(0.0)`).
#[test]
fn the_row_under_the_pointer_is_washed() {
    let (width, height) = (400i32, 300i32);
    let backdrop = [90u8, 60, 30];
    let palette = ChromePalette {
        background: [30, 34, 42],
        foreground: [198, 202, 210],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");

    // Hover index 1 (second row).
    let hovered = 1usize;
    let rows = three_rows();
    let popup = menu_popup_from_point(a_point(), width, height, 96, &rows);

    let band = |index: usize| {
        let top = popup.rows_top + index as i32 * popup.row_height;
        (top, top + popup.row_height)
    };
    let page = [
        palette.background[2],
        palette.background[1],
        palette.background[0],
    ];

    // Sample at (panel.left + 2, band.top + 2): inside the left pad, left of the
    // marker column (panel.left + 6) and clear of hairline, labels and marks.
    let background_of = |buffer: &[u8], index: usize| {
        let (top, _) = band(index);
        let at = (((top + 2) * width) as usize + (popup.panel.left + 2) as usize) * 4;
        [buffer[at], buffer[at + 1], buffer[at + 2]]
    };

    let mut buffer = vec![0u8; (width * height * 4) as usize];
    for pixel in buffer.as_chunks_mut::<4>().0 {
        pixel[0] = backdrop[0];
        pixel[1] = backdrop[1];
        pixel[2] = backdrop[2];
        pixel[3] = 255;
    }
    paint_menu_popup(
        &mut buffer,
        width,
        &palette,
        &popup,
        &rows,
        Some(hovered),
        &surface,
        1.0,
    );

    assert_ne!(
        background_of(&buffer, hovered),
        page,
        "the row under the pointer is washed, not the panel's own page"
    );
    for other in [0usize, 2] {
        assert_eq!(
            background_of(&buffer, other),
            page,
            "a row the pointer is not on is the panel's own page"
        );
    }
}

/// Door arrows (`src/text/pin_chrome/menu.rs::paint_menu_popup_at`): every
/// `MenuMark::Door` row draws a filled triangle at the panel's right when
/// `MenuPopup::arrow != None`; non-door rows draw none. `two_doors()` has doors at
/// rows 0 and 2 and the answering check at row 1. `Right` apex = `center_x + half`,
/// `Left` apex = `center_x - half`.
#[test]
fn a_door_row_carries_the_arrow_and_a_row_that_answers_carries_none() {
    let (width, height) = (620i32, 300i32);
    let backdrop = [90u8, 60, 30];
    let palette = ChromePalette {
        background: [30, 34, 42],
        foreground: [198, 202, 210],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");

    // Paint the same menu with `MenuArrow` None / Right / Left; arrow ink is the
    // pixel diff against the None paint within the row's right band.
    let rows = two_doors();
    let paint = |arrow: MenuArrow| -> Vec<u8> {
        let mut popup = menu_popup_from_point(a_point(), width, height, 96, &rows);
        popup.arrow = arrow;
        let mut buffer = vec![0u8; (width * height * 4) as usize];
        for pixel in buffer.as_chunks_mut::<4>().0 {
            pixel[0] = backdrop[0];
            pixel[1] = backdrop[1];
            pixel[2] = backdrop[2];
            pixel[3] = 255;
        }
        paint_menu_popup(
            &mut buffer,
            width,
            &palette,
            &popup,
            &rows,
            None,
            &surface,
            1.0,
        );
        buffer
    };

    let base = menu_popup_from_point(a_point(), width, height, 96, &rows);
    // Scan columns `panel.right - 25 .. panel.right - 3`: covers the arrow
    // (centre `panel.right - pad - half`, half 3.5 px at 96 DPI) and skips the hairline.
    let columns = base.panel.right - 25..base.panel.right - 3;

    let plain = paint(MenuArrow::None);
    let right = paint(MenuArrow::Right);
    let left = paint(MenuArrow::Left);

    // Arrow ink = pixels in the row's band/columns that differ from the None paint;
    // labels are identical in both paints, so only arrows contribute.
    let arrow_ink = |buffer: &[u8], index: usize| -> Vec<(i32, i32)> {
        let band = base.bands[index];
        let mut ink = Vec::new();
        for y in band.top..band.top + band.height {
            for x in columns.clone() {
                let at = ((y * width + x) as usize) * 4;
                if buffer[at..at + 3] != plain[at..at + 3] {
                    ink.push((x, y));
                }
            }
        }
        ink
    };

    // Every door row has ink for both Right and Left; the middle answering row has none.
    for pointed in [&right, &left] {
        for door in [0usize, 2] {
            assert!(
                !arrow_ink(pointed, door).is_empty(),
                "door row {door} carries an arrow where its panel is beside it"
            );
        }
        assert!(
            arrow_ink(pointed, 1).is_empty(),
            "a row that answers carries no arrow"
        );
    }

    // Direction check: Left's base (cx + half) is on the right and its apex
    // (cx - half) on the left, so mean x of Left ink > mean x of Right ink.
    let mean =
        |ink: &[(i32, i32)]| ink.iter().map(|&(x, _)| x as f64).sum::<f64>() / ink.len() as f64;
    let right_ink = arrow_ink(&right, 2);
    let left_ink = arrow_ink(&left, 2);
    assert!(
        mean(&left_ink) > mean(&right_ink),
        "the left-pointing arrow's ink sits further right than the right-pointing one's"
    );
}

/// Flyout-down paint carries only the main menu panel: the region right of
/// `panel.right + scaled(MENU_PANEL_GAP_PIXELS)` (4 px at 96 DPI) across the
/// `Seek` row's band stays equal to the backdrop; the door arrow lives inside the
/// panel at `panel.right - pad - half`.
#[test]
fn the_flyout_s_panel_is_not_painted_while_the_flyout_is_down() {
    let (width, height) = (620i32, 300i32);

    // Backdrop colour unlike any theme ink/page.
    let backdrop = [90u8, 60, 30];
    let palette = ChromePalette {
        background: [30, 34, 42],
        foreground: [198, 202, 210],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");

    let rows = three_rows();
    let popup = menu_popup_from_point(a_point(), width, height, 96, &rows);
    let mut buffer = vec![0u8; (width * height * 4) as usize];
    for pixel in buffer.as_chunks_mut::<4>().0 {
        pixel[0] = backdrop[0];
        pixel[1] = backdrop[1];
        pixel[2] = backdrop[2];
        pixel[3] = 255;
    }
    paint_menu_popup(
        &mut buffer,
        width,
        &palette,
        &popup,
        &rows,
        None,
        &surface,
        1.0,
    );

    // Room the flyout would occupy if up: x in [panel.right + 4, width) over the
    // Seek row's band (rows_top + 2 * row_height). The 620 px window leaves room,
    // so emptiness proves nothing was painted there.
    let seek_top = popup.rows_top + 2 * popup.row_height;
    for y in seek_top..seek_top + popup.row_height {
        for x in popup.panel.right + 4..width {
            let at = ((y * width + x) as usize) * 4;
            assert_eq!(
                &buffer[at..at + 3],
                &backdrop,
                "the flyout's panel is not painted while the flyout is down"
            );
        }
    }
}

/// Panel paint = tooltip chrome (`src/text/pin_chrome/bubble.rs::paint_tooltip`):
/// black 0.32 shadow offset down, flat `palette.hover(0.0)` opaque page,
/// `palette.hover(0.15)` 1 px hairline, and row label/mark ink composited over it.
#[test]
fn a_menu_is_painted_as_a_panel_of_the_theme_over_what_is_behind_it() {
    let (width, height) = (400i32, 300i32);

    // Backdrop colour unlike any theme ink/page.
    let backdrop = [90u8, 60, 30];
    let mut buffer = vec![0u8; (width * height * 4) as usize];
    for pixel in buffer.as_chunks_mut::<4>().0 {
        pixel[0] = backdrop[0];
        pixel[1] = backdrop[1];
        pixel[2] = backdrop[2];
        pixel[3] = 255;
    }

    let palette = ChromePalette {
        background: [30, 34, 42],
        foreground: [198, 202, 210],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");
    let rows = three_rows();
    let popup = menu_popup_from_point(a_point(), width, height, 96, &rows);
    paint_menu_popup(
        &mut buffer,
        width,
        &palette,
        &popup,
        &rows,
        None,
        &surface,
        1.0,
    );

    // Bottom pad pixel (panel.bottom - 2, midpoint x) is opaque page colour: clear
    // of rows/labels (which occupy the middle) and of the hairline on the edge.
    let pad = (
        popup.panel.bottom - 2,
        (popup.panel.left + popup.panel.right) / 2,
    );
    let at = ((pad.0 * width + pad.1) as usize) * 4;
    assert_eq!(
        &buffer[at..at + 3],
        &[
            palette.background[2],
            palette.background[1],
            palette.background[0]
        ],
        "the panel is the theme's page colour"
    );
    assert_eq!(buffer[at + 3], 255, "and it is opaque there");

    // Each row band has at least one pixel that is neither page nor backdrop
    // (label, mark or door arrow ink).
    let page = [
        palette.background[2],
        palette.background[1],
        palette.background[0],
    ];
    let behind = [backdrop[2], backdrop[1], backdrop[0]];
    for index in 0..rows.len() {
        let row_top = popup.rows_top + index as i32 * popup.row_height;
        let mut ink = 0;
        for y in row_top..row_top + popup.row_height {
            for x in popup.panel.left..popup.panel.right {
                let at = ((y * width + x) as usize) * 4;
                if buffer[at..at + 3] != page && buffer[at..at + 3] != behind {
                    ink += 1;
                }
            }
        }
        assert!(ink > 0, "row {index} is written in the ink");
    }
}

/// INVARIANT: `src/text/pin_chrome/menu.rs::paint_menu_popup_at` with a panel-sized
/// `DibSurface` and `surface_origin = (panel.left, panel.top)` yields byte-identical
/// output to whole-window `paint_menu_popup`.
/// `src/ui/preview_window/pin_bubble.rs::render_pin_bubble` keeps a panel-sized
/// surface between paints; the paint translates label boxes by `-surface_origin` and
/// `composite_text_into` clips against the surface rect.
#[test]
fn a_panel_sized_surface_paints_the_same_menu_as_a_whole_window_one() {
    let (width, height) = (320i32, 240i32);
    let palette = ChromePalette {
        background: [30, 34, 42],
        foreground: [198, 202, 210],
        accent: [86, 182, 194],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let rows = three_rows();
    let popup = menu_popup_from_point((60, 30), width, height, 96, &rows);
    let panel = popup.panel;
    let (panel_width, panel_height) = (panel.right - panel.left, panel.bottom - panel.top);

    let full_surface = DibSurface::create(width as u32, height as u32).expect("a surface");
    let mut full = vec![0u8; (width * height * 4) as usize];
    paint_menu_popup(
        &mut full,
        width,
        &palette,
        &popup,
        &rows,
        Some(1),
        &full_surface,
        1.0,
    );

    let panel_surface =
        DibSurface::create(panel_width as u32, panel_height as u32).expect("a surface");
    let mut sized = vec![0u8; (width * height * 4) as usize];
    paint_menu_popup_at(
        &mut sized,
        width,
        &palette,
        &popup,
        &rows,
        Some(1),
        &panel_surface,
        1.0,
        (panel.left, panel.top),
    );

    assert_eq!(
        sized, full,
        "the panel-sized surface paints the same labels and marks as the whole window's"
    );
}
