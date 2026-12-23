use super::super::menu::{
    MENU_MARKER_ROOM_PIXELS, MENU_PAD_PIXELS, MENU_PANEL_MIN_PIXELS, MENU_PANEL_RIGHT_ROOM_PIXELS,
    MENU_PANEL_WIDTH_PIXELS,
};
use super::*;

/// The rows the card's menu carries: the two that turn a mode
/// on and off, and the one that opens the seek choices — a door,
/// the way the card's own Seek row is. Which of them is the one in
/// force is what the marks say.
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

/// The rows a card's own menu carries: the two doors its flyouts hang from and
/// the check between them, in the words a pinned sound's card puts on them
/// (see `pin_menu::menu_rows`).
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

/// The rows of a menu whose first and last rows are doors and whose middle row answers:
/// the shape a card's own menu has, where both rows that open a flyout carry the arrow a
/// door carries and the row between them carries none (see `pin_menu::menu_rows`).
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

/// The point a menu is opened at in these tests, in the window's own
/// coordinates: somewhere that leaves room for a flyout to its right at
/// the widths the flyout cases are asked of.
fn a_point() -> (i32, i32) {
    (300, 40)
}

/// The row a card's flyout is opened from and hung on, counted the way a hand counts the
/// rows of a menu: the menu's last row here, which is the row its Seek row is. The rows
/// these tests hand over carry no rules between them, so the row a hand counts is the row
/// itself (see `pin_chrome::MenuRowBand`).
fn last_row(rows: &[MenuRow]) -> usize {
    rows.len() - 1
}

/// The menu opens with its top-left at the point the right-click landed,
/// and its rows are held in from its own ends by the pad the panel is
/// drawn with, so a row is never the panel's edge.
#[test]
fn the_menu_opens_at_the_point_the_click_landed() {
    let rows = three_rows();
    let popup = menu_popup_from_point((120, 40), 400, 300, 96, &rows);

    // The panel's own top-left corner is the point itself, where the
    // window leaves it room.
    assert_eq!(
        (popup.panel.left, popup.panel.top),
        (120, 40),
        "the panel's top-left is the point the click landed"
    );

    // The rows are held in from the panel's own ends by the pad the
    // panel is drawn with.
    assert!(popup.rows_top > popup.panel.top);
    let rows_bottom = popup.rows_top + rows.len() as i32 * popup.row_height;
    assert!(rows_bottom < popup.panel.bottom);

    // And the panel is inside the window it belongs to.
    assert!(popup.panel.right <= 400);
    assert!(popup.panel.bottom <= 300);
}

/// A rule between two groups of rows takes half a row and no more: there is nothing on it
/// to read or answer, so a panel holding one is shorter than a panel of the same rows with a
/// row in the rule's place.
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

/// A menu asked for near an edge is held inside the window: a panel off
/// the side of a window is a row a hand cannot reach, and one off the
/// bottom is rows that cannot be read at all. The window's own scale
/// changes the panel's size, so the holding is asked of more than one.
#[test]
fn a_menu_that_would_run_off_the_window_stays_inside_it() {
    let rows = three_rows();

    // A window too narrow to hold the panel with its left at the point:
    // the panel is held at the window's own left rather than running off
    // it. The window is narrower than the panel the menu's own rows
    // measure to, which is what makes it too narrow.
    let narrow = menu_popup_from_point((90, 0), 60, 300, 96, &rows);
    assert_eq!(
        narrow.panel.left, 0,
        "a narrow window holds the panel at its left"
    );
    assert!(narrow.panel.right <= 60);

    // A point near the window's own right edge: the panel is moved back
    // until its own right edge is the window's.
    let right = menu_popup_from_point((380, 0), 400, 300, 96, &rows);
    assert_eq!(
        right.panel.right, 400,
        "a panel that would run off the right is moved back to the edge"
    );

    // A short window: a point near the bottom puts the panel off it, so
    // the panel is moved up until its own bottom edge is the window's.
    let short = menu_popup_from_point((10, 200), 400, 120, 96, &rows);
    assert!(
        short.panel.bottom <= 120,
        "the panel does not run off the bottom"
    );
    assert!(
        short.panel.top >= 0,
        "and it is still a panel of the window"
    );

    // And the same two holdings at a display's own larger scale, where
    // the panel is bigger than it is at 96 DPI.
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

/// The main menu's own panel is only as wide as its longest
/// row: a menu whose longest row is longer than the card's
/// own ("Shuffle") is a wider panel at the same
/// display's own scale, and the room the longest row's label
/// asks for moves with the display's own scale the way the
/// labels' does — double the scale, and the text room is
/// roughly doubled, the way a hinted font's own rounding
/// leaves it.
#[test]
fn the_main_menu_is_only_as_wide_as_its_longest_row() {
    // A menu whose longest row is longer than the card's
    // own longest: the same three rows, the first carrying
    // a label no other row comes near.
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

    // The same display's own scale: the longer row's panel
    // is the wider one.
    assert!(
        panel_width(&longer_rows, 96) > panel_width(&three_rows(), 96),
        "a longer row is a wider panel at the same scale"
    );

    // Double the display's own scale: the room the longest
    // row's label asks for — the panel less the marks' room,
    // the pad and the right room — is roughly doubled.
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

/// The main menu's panel is exactly its longest row's
/// measurement, at the display's own scale and in the theme's
/// own face, plus the room the marks stand in, the pad the
/// panel holds its rows in on its left, and the room it holds
/// to the right of its longest row — the arithmetic of the
/// width, not a size of its own.
#[test]
fn the_main_menu_panel_is_the_longest_row_plus_the_marks_and_the_rooms() {
    let rows = three_rows();
    let popup = menu_popup_from_point(a_point(), 620, 300, 96, &rows);

    // The longest of the rows the panel was handed, measured
    // the way the panel's own labels are painted: the theme's
    // face at the display's own scale, on a throwaway context.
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

/// A menu of the shortest rows does not collapse the panel
/// below the floor: the panel is never narrower than the
/// narrowest panel a hand can read, whatever its rows
/// measure, which is what keeps a menu of one-character
/// rows a panel rather than a sliver.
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

    // And the floor is what holds it there: the rows alone ask
    // for less than it, so the panel is wider than its own
    // rows are.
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

/// Every panel is measured from its own rows, the flyout's as well as the main menu's: the
/// seek flyout's panel is its longest row's own measurement plus the marks' room and the
/// pads, so a flyout of short rows is a panel that hugs them rather than one with an empty
/// side of it — and a longer row is a wider panel at the same display's own scale, the way
/// the main menu's own panel is. The room the two panels are placed in is still the fixed
/// one, which is what the arrows' side is answered from (see `menu_flyout_tier`).
#[test]
fn every_flyout_panel_is_measured_from_its_own_rows() {
    let menu_rows = three_rows();

    /// The width a panel of these rows measures to: the longest of their labels as the
    /// theme draws it at the display's own scale, plus the room the marks stand in, the pad
    /// the panel holds its rows in and the room it holds to the right of its longest row —
    /// the arithmetic the main menu's own width is (see `menu_main_panel_width`).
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

    // The panel follows the rows it holds rather than being one size for every flyout: a
    // longer row is a wider panel.
    let width_of = |choices: &[MenuRow], dpi: u32| {
        let menu = menu_popup_from_point(a_point(), 900, 300, dpi, &menu_rows);
        let placed = menu_flyout_from_menu(&menu, 900, 300, dpi, last_row(&menu_rows), choices);
        placed.popup.panel.right - placed.popup.panel.left
    };
    assert!(
        width_of(&longer_flyout_rows(), 96) > width_of(&four_choices(), 96),
        "a longer row is a wider flyout panel at the same scale"
    );

    // And the room the tier gives a flyout is the room a flyout panel measures inside of,
    // which is what lets the tier place the two panels before either is measured: the four
    // seeks' own panel is narrower than it.
    assert!(
        width_of(&four_choices(), 96) < text_paint::scaled(MENU_PANEL_WIDTH_PIXELS as i32, 1.0),
        "the flyout's own rows measure inside the fixed room the tier places them in"
    );
}

/// Both panels stay inside a window narrower than either of
/// them: the main menu's measured width is held to the
/// window's own — and the flyout's own panel is narrowed
/// beside it — so a window too narrow for the panels is
/// still a window they are painted wholly inside, the paint
/// held to the window's bounds wherever a panel would run
/// past them.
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

    // Both panels are inside the window, at the width the
    // clamps hold them to: the main menu's measured width is
    // the window's own, and the flyout's own panel is the
    // half the window leaves beside it or its own rows'
    // measurement, whichever is the narrower.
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

    // And both panels paint, into a buffer of the window's own
    // size: what the paint lands is inside the window, which
    // is every pixel there is — a panel that would run past
    // the window's edges is clipped to them, the way the
    // placement already holds it. The page colour at a
    // pixel of the panel's own bottom pad, which no row's
    // label or mark is drawn in, is what a painted panel
    // looks like.
    let page = [
        palette.background[2],
        palette.background[1],
        palette.background[0],
    ];
    let mut buffer = vec![0u8; (width * height * 4) as usize];
    // A pixel of the panel's own bottom pad, two rows above its
    // edge — the row the hairline is drawn in is the edge's own,
    // and no row's label or mark is drawn in the pad.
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

/// A row the window is not offering is the panel's own text given up toward the panel, mark and
/// all, and it is the one row the panel is painted with nothing under: a hand over it is a hand over
/// a row that is not one, and a wash would be the panel saying it is (see `MenuRow::disabled`).
///
/// The comparison is made on whole panels rather than on one ink at a time: a row painted faded with
/// its band still washed would be a row that reads as a row that answers, which is the one thing the
/// ink alone cannot undo.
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

    // Two rows of the panel, the second of them the hand-off: a rule above them keeps the panel's
    // own geometry out of the comparison, and a check on the second says the mark is faded with the
    // label rather than instead of it.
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

    // The band the hand-off row is drawn in, and the colours it is made of: the surface's own order
    // is blue, green, red, alpha, and a pixel is a colour read backwards out of it.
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

    // Nothing under the hand: the row the window offers is drawn in the panel's own ink, and the one
    // it does not offer in the ink of what a window no longer offers.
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

    // A hand on the row the window offers washes it, and the same hand on the one it does not offer
    // changes nothing at all: the two panels are the same bytes.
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
    // The panel is a picture of two rows either way, so the faded row is a row and not a hole.
    assert!(given_up.len() > 2, "the row is still drawn: {:?}", given_up);
}

/// The rows the seek flyout holds: the four seek
/// choices, in the order the menu lists them in, with
/// the one in force carrying its disc.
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

/// A flyout's rows whose longest row is longer than the
/// four choices' own longest ("From the Middle"): a set
/// the flyout's fixed width is asked of, to show the
/// width does not follow its rows.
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

/// The seek flyout hangs right of the main menu's own
/// right edge, top-aligned with the Seek row — the main
/// menu's third row — so the menu the flyout came from
/// stays wholly visible beside it, and the Seek row's
/// arrow points that way. The window is one the flyout
/// fits in beside the menu at the point, which is asked
/// of more than one width and one display's own scale,
/// because the scale is what sizes the two panels.
#[test]
fn the_seek_flyout_hangs_right_of_the_menu_on_the_seek_row() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    // A window the flyout fits in beside the menu at the
    // point, at the scale of a 96-DPI display and at
    // a second width: the gap the flyout is held off the
    // menu by is four logical pixels at 96 DPI.
    for width in [620i32, 700i32] {
        let placed = menu_flyout_from_menu(
            &menu_popup_from_point(a_point(), width, 300, 96, &menu_rows),
            width,
            300,
            96,
            last_row(&menu_rows),
            &flyout_rows,
        );

        // The menu is left where the point anchored it, and
        // the flyout's left edge is a small gap right of its
        // own right edge, its top the Seek row's own top —
        // the row the flyout is hung from.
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

        // Both panels are inside the window they belong to.
        for panel in [placed.menu.panel, placed.popup.panel] {
            assert!(panel.left >= 0, "the panel is not off the window's left");
            assert!(panel.right <= width, "nor off its right");
            assert!(panel.top >= 0, "nor off its top");
            assert!(panel.bottom <= 300, "nor off its bottom");
        }
    }

    // The same placement at a display's own larger scale,
    // where both panels are bigger than they are at 96 DPI
    // and the gap is the six logical pixels that is.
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

/// The flyout hangs from the row it was opened from rather than from the panel's last
/// row: the Jump row's flyout is top-aligned with the Jump row — the menu's own first —
/// so a panel beside a row sits beside the row a hand pressed or rested on, which is what
/// makes the two panels read as one menu (see `pin_menu::pinned_menu_paint`).
#[test]
fn the_flyout_hangs_on_the_row_it_was_opened_from() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    let menu = menu_popup_from_point(a_point(), 900, 300, 96, &menu_rows);

    // Hung from the first row: the flyout's top is that row's own band top, and not the
    // top of the row below it.
    let first = menu_flyout_from_menu(&menu, 900, 300, 96, 0, &flyout_rows);
    assert_eq!(
        first.popup.panel.top, menu.bands[0].top,
        "the Jump flyout hangs on the Jump row"
    );
    assert_ne!(
        first.popup.panel.top, menu.bands[1].top,
        "and not on the row below it"
    );

    // And hung from the last row: the top moves down with the row it was opened from, by a
    // row's own height here, where no rule sits between the rows.
    let last = menu_flyout_from_menu(&menu, 900, 300, 96, last_row(&menu_rows), &flyout_rows);
    // And hung from the middle row: the top follows the row it was opened from, whatever
    // the row is.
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

/// Where the flyout does not fit right of the menu, it flips to
/// the menu's own left, a small gap off its left edge with the same top
/// alignment — the standard Windows behavior — and the Seek row's
/// arrow flips with it. The menu is not moved to make room on the
/// right; it stays where the point anchored it, at whatever width
/// its own rows measure to.
#[test]
fn the_seek_flyout_flips_left_where_it_does_not_fit_right() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    // A window the flyout does not fit in beside the menu
    // where the point anchored it: the menu's own right edge
    // and the gap and the flyout's fixed room together run
    // past the window's own right, so the flyout goes to the
    // menu's left.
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

        // The menu is left where the point anchored it — the
        // flyout's placement does not move it to make room on
        // the right, whatever width the menu's own rows
        // measure to — and both panels are inside the window.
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

    // A flyout wider than the room the menu leaves, in a window too narrow for the two
    // panels: it is narrowed to that room and held at the window's own left edge, so it stands
    // beside the menu it came from rather than over it or off the window.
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

/// The Seek row carries its arrow whenever the menu is up, whether
/// its flyout is up or not: the arrow is a property of the main
/// menu's own panel, answered from the same tier the flyout's own
/// placement asks (see `menu_flyout_tier`), so the row says it opens
/// a submenu before the submenu is there — the way every submenu
/// door reads. Asked of every tier a window gives the pair, at more
/// than one display's own scale, which is what sizes the panels.
#[test]
fn the_seek_row_carries_its_arrow_while_the_flyout_is_down() {
    let rows = three_rows();

    // The tiers, at the widths that give them: a window the flyout
    // fits in right of the menu at the point, a window wide enough
    // only for the flyout to the menu's left, and a window too narrow
    // for the two panels beside each other, where the flyout is
    // narrowed into the side with the more room — the arrows pointing
    // the side the flyout took.
    let placements = [
        (620i32, 300i32, 96u32, MenuArrow::Right), // the flyout fits right
        (400, 300, 96, MenuArrow::Left),           // the flyout flips left
        (180, 300, 96, MenuArrow::Left),           // narrowed into the menu's left
        (760, 300, 144, MenuArrow::Right),         // fits right, larger scale
        (500, 300, 144, MenuArrow::Left),          // flips left, larger scale
        (250, 300, 144, MenuArrow::Left),          // narrowed into the menu's left
    ];

    for (width, height, dpi, arrow) in placements {
        let popup = menu_popup_from_point(a_point(), width, height, dpi, &rows);
        assert_eq!(
            popup.arrow, arrow,
            "the Seek row's arrow points the way its flyout opens, with the flyout down ({}x{} at {} DPI)",
            width, height, dpi
        );

        // The panel itself is the main menu's own placement: the anchor
        // held inside the window, and the whole panel inside it — the
        // tier answers where the flyout goes and never moves the menu.
        assert!(popup.panel.left >= 0 && popup.panel.right <= width);
        assert!(popup.panel.top >= 0 && popup.panel.bottom <= height);
    }
}

/// The arrow the main menu carries while the flyout is down is the side
/// the flyout opens on when it does open: the arrow and the flyout's
/// placement are one computation, the same tier asked of the same panel
/// (`menu_flyout_tier`), so the arrow cannot disagree with the flyout —
/// and it does not move when the flyout comes up. Asked of every tier a
/// window gives the pair.
#[test]
fn the_arrow_while_the_flyout_is_down_is_the_side_the_flyout_opens_on() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    let placements = [
        (620i32, 300i32, 96u32), // the flyout fits right
        (400, 300, 96),          // the flyout flips left
        (250, 300, 96),          // narrowed into the menu's left
        (760, 300, 144),         // fits right, larger scale
        (500, 300, 144),         // flips left, larger scale
        (250, 300, 144),         // narrowed into the menu's left
    ];

    for (width, height, dpi) in placements {
        // The panel as the main menu's own placement answers it, with the
        // flyout down, and the arrow it carries.
        let down = menu_popup_from_point(a_point(), width, height, dpi, &menu_rows);
        assert_ne!(
            down.arrow,
            MenuArrow::None,
            "the Seek row carries an arrow while the menu is up ({}x{} at {} DPI)",
            width,
            height,
            dpi
        );

        // The same panel with the flyout up: the two placed together,
        // the flyout beside the menu.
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

        // And the flyout's panel is on the side the arrow points: right
        // of the menu where the arrow points right, left of it where the
        // arrow points left.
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

/// Both panels stay inside the window at every width: where the
/// flyout fits on neither side of the menu it is anchored at — a
/// window too narrow for the two panels beside each other — the flyout
/// is narrowed into the room the menu leaves on the side with the more
/// of it, and the menu is left where the point anchored it and as wide
/// as its own rows measure to. A window too short to hold the
/// flyout below the Seek row is a flyout held at the window's own
/// bottom, the same holding the menu's own panel has. Each holding is
/// asked of more than one display's own scale.
#[test]
fn both_panels_stay_inside_the_window_at_every_width() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    // A window too narrow for the two panels beside each other at the
    // fixed room: the menu is left where the point anchored it, at its
    // own width, and the flyout is narrowed into the room that side
    // leaves rather than being laid over the menu or off the window.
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

    // And the same holding at a display's own larger scale.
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

    // A window too short to hold the flyout below the Seek
    // row: the flyout is held at the window's own bottom,
    // moved up from the row it is aligned with, and the menu
    // is still inside the window.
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

/// While the flyout is up, the menu it came from stays
/// wholly visible and uncovered: every row of the menu is
/// inside the window, and the flyout's panel does not reach
/// into the menu's own — the flyout is beside the menu, not
/// over it. Asked of the placements a window gives the pair:
/// the flyout at the menu's side, the menu held where it stands
/// with the flyout flipped to its left, and the flyout narrowed
/// into the room the menu leaves on a window too small for the two
/// panels beside each other.
#[test]
fn every_menu_row_stays_visible_and_uncovered_while_the_flyout_is_up() {
    let menu_rows = three_rows();
    let flyout_rows = four_choices();

    let placements = [
        (620i32, 300i32, 96u32), // the flyout to the menu's right
        (400, 300, 96),          // flipped to the menu's left
        (250, 300, 96),          // narrowed into the menu's left
        (500, 300, 144),         // flipped left at a larger scale
        (250, 300, 144),         // narrowed into the menu's left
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

        // The flyout is beside the menu, not over it: its panel
        // lies wholly off one of the menu's own sides, so no row
        // of the menu is covered — the flyout is to the menu's
        // right where it fits there and to its left where it does
        // not (see `menu_flyout_from_menu`).
        assert!(
            flyout.panel.left >= menu.panel.right || flyout.panel.right <= menu.panel.left,
            "the flyout does not cover the menu ({}x{} at {} DPI)",
            width,
            height,
            dpi
        );

        // Every row of the menu is inside the window: the
        // rows' own band, from the first row's top to the last
        // row's bottom, held between the window's own edges
        // with the panel it is drawn in.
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

        // And the flyout is inside the window too, which is
        // what keeps it reachable.
        assert!(flyout.panel.left >= 0 && flyout.panel.right <= width);
        assert!(flyout.panel.top >= 0 && flyout.panel.bottom <= height);
    }
}

/// A right-click at the middle of a pinned card's own window — the point where
/// neither side of the menu holds the fixed room the flyout's tier places a
/// flyout in — leaves the menu where the click put it and at the width its own
/// rows measure to, with the flyout beside it on the side that has the room, at
/// its own rows' width. The menu is not moved to the window's edge and not held
/// at half the window's width, and the flyout is not widened with it: both
/// panels are their own rows' own, and the arrows say which side the flyout
/// took.
#[test]
fn a_menu_opened_at_the_middle_of_a_card_stays_where_the_click_put_it() {
    let menu_rows = card_rows();
    let flyout_rows = four_choices();

    // A window of a pinned card's own width, at a display's own larger scale:
    // wide enough to hold the menu's own panel inside it, and narrower than
    // the menu and the flyout side by side at the fixed room — which is the
    // room the tier decides the side with, and not the room the two panels
    // ask for (see `menu_flyout_tier`).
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

    /// The width a panel of these rows measures to: the longest of their labels
    /// as the theme draws it at the display's own scale, plus the room the marks
    /// stand in, the pad the panel holds its rows in and the room it holds to
    /// the right of its longest row — the arithmetic the panel's own width is
    /// (see `menu_main_panel_width`).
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

    // The menu is where the click put it: it was not moved to the window's
    // own edge to make the flyout room, and it keeps the width its own rows
    // measure to rather than being held at half the window's width.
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

    // The flyout is beside it on the side that has the room, at its own
    // rows' width again rather than half the window's, and it covers none
    // of the menu.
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

    // Both panels are inside the window they belong to.
    for panel in [placed.menu.panel, placed.popup.panel] {
        assert!(panel.left >= 0, "a panel is off the window's left");
        assert!(panel.right <= width, "a panel is off the window's right");
        assert!(
            panel.top >= 0 && panel.bottom <= height,
            "or off its top or bottom"
        );
    }
}

/// A window that leaves no room beside the menu for a panel a hand can read
/// — narrower than the menu's own panel and the room a flyout is worth
/// opening in, on either side of it — is the one case the two panels share the
/// window: the menu at its own left edge and the flyout at its right, each the
/// half the window leaves, rather than a flyout narrowed to a sliver beside
/// the menu the click put up.
#[test]
fn a_window_that_leaves_no_room_for_a_flyout_splits_the_two_panels() {
    let menu_rows = card_rows();
    let flyout_rows = four_choices();

    // A window narrower than the menu's own panel: the menu is held to the
    // window's own width, and what it leaves either side of itself is less
    // than a panel a hand can read.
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

    // The two panels share the window between them: the menu at its own left
    // edge, the flyout right of it at its own right edge.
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

    // Both panels are inside the window they belong to, and neither is
    // narrower than a panel a hand can read.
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

/// A point answers a row only inside the rows: the pad the panel is
/// drawn with above and below them is no row at all, and neither is
/// anywhere outside the panel, above it or below it — a press there is
/// a press outside the menu, which is what closes it.
#[test]
fn a_point_is_a_row_only_inside_the_rows() {
    let popup = menu_popup_from_point(a_point(), 400, 300, 96, &three_rows());

    let middle_x = (popup.panel.left + popup.panel.right) / 2;
    let row_middle = |index: i32| popup.rows_top + index * popup.row_height + popup.row_height / 2;

    assert_eq!(menu_row_at(&popup, middle_x, row_middle(0)), Some(0));
    assert_eq!(menu_row_at(&popup, middle_x, row_middle(1)), Some(1));
    assert_eq!(menu_row_at(&popup, middle_x, row_middle(2)), Some(2));
    // The last row's own bottom pixel is still that row.
    assert_eq!(
        menu_row_at(&popup, middle_x, popup.rows_top + 3 * popup.row_height - 1),
        Some(2)
    );

    // The pad above the rows and the pad below them.
    assert_eq!(menu_row_at(&popup, middle_x, popup.rows_top - 1), None);
    assert_eq!(
        menu_row_at(&popup, middle_x, popup.rows_top + 3 * popup.row_height),
        None
    );
    // Outside the panel's own edges, and above and below the panel.
    assert_eq!(
        menu_row_at(&popup, popup.panel.left - 1, row_middle(0)),
        None
    );
    assert_eq!(menu_row_at(&popup, popup.panel.right, row_middle(0)), None);
    assert_eq!(menu_row_at(&popup, middle_x, popup.panel.top - 1), None);
    assert_eq!(menu_row_at(&popup, middle_x, popup.panel.bottom), None);
}

/// A row's mark is painted in the room the labels are held away
/// from, and each kind of mark is its own art there: a check row the
/// check alone — no box — where the setting is on and nothing at all
/// where it is off, and a choice of a seek page its disc. The row that
/// carries no mark carries nothing there at all.
#[test]
fn a_check_row_carries_a_check_alone_and_a_choice_its_disc() {
    let (width, height) = (400i32, 300i32);

    // What is behind the menu: a flat colour the theme holds
    // nothing of, so the panel and what is drawn in it are
    // told apart from it.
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

    // The room the marks stand in: the pad the panel holds its
    // rows in and the column the marks are centred in, inside
    // the hairline that keeps the panel off what is behind it
    // and short of the labels it holds.
    let marks = popup.panel.left + 1..popup.panel.left + 22;

    /// The pixels of a band of the buffer that are neither the
    /// panel's own page nor what was behind it, which is what
    /// a mark being drawn means.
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

    // The mark of a row is centred in the room the labels are
    // held away from, which is where its art is measured from.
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

    // The checked row: a check mark in the room and nothing
    // around it — the box is gone. Its ink is held near the
    // mark's own centre, which is what a check alone is rather
    // than the square that used to be drawn around one.
    let checked = row_ink(0);
    assert!(!checked.is_empty(), "a checked row carries its check");
    assert!(
        near_to(&checked, centre(0), 5.0),
        "the check alone stands in the room, with no box around it"
    );
    // And the check is a check and not a dot: its ink lies on
    // both sides of the mark's own centre column.
    assert!(
        checked.iter().any(|&(x, _)| (x as f32 + 0.5) < centre(0).0)
            && checked.iter().any(|&(x, _)| (x as f32 + 0.5) > centre(0).0),
        "the check reaches across its own middle"
    );

    // The row whose setting is off: nothing at all in the room —
    // no empty box, no mark.
    assert!(
        row_ink(1).is_empty(),
        "a setting that is off carries nothing at all"
    );

    // The row that carries no mark: nothing at all in the room.
    assert!(row_ink(2).is_empty(), "the Seek row carries no mark");

    // The disc of a choice in force: ink held near the mark's
    // own centre and nowhere else, which is what a disc is
    // rather than a box.
    let bullet = row_ink(3);
    assert!(!bullet.is_empty(), "a choice in force carries its disc");
    assert!(
        near_to(&bullet, centre(3), 4.0),
        "the mark of a choice is a disc, held near the centre"
    );
}

/// A row under the pointer is washed: the band the pointer is on is
/// painted the theme's own lift, and no other row is — which is what
/// tells a hand where on the menu it is about to land.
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

    // The row under the pointer is the second one, and the menu is
    // painted with it asked for.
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

    // A pixel of a row that is the row's own colour and nothing
    // else: the far pad at the row's own left, left of the marker
    // column, where no label or mark is drawn.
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

/// A door row carries an arrow at its own right, pointing toward the
/// side the panel it opens sits on: a filled triangle whose ink is on that row
/// and nowhere else, and whose point is the side the placement chose. Every door
/// row carries one — a card's menu has two of them — and a row that answers
/// rather than opening anything carries none, whatever side the tier answered.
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

    // The same menu painted once with no arrow at all, once with the
    // arrows pointing right and once pointing left. The ink in the band
    // at a row's own right is the arrow's.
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
    // The band at a row's own right that the arrow stands in: from a
    // little inside the panel's right edge to a little inside it again,
    // short of the hairline the panel is outlined with.
    let columns = base.panel.right - 25..base.panel.right - 3;

    let plain = paint(MenuArrow::None);
    let right = paint(MenuArrow::Right);
    let left = paint(MenuArrow::Left);

    // What an arrow adds to a paint, in a row: the pixels of that row's own right band
    // that the same paint with no arrow at all did not draw. It is the arrow and nothing
    // else — a row's label is the same either way — which is why a row that carries no
    // arrow has nothing here whatever side the tier answered.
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

    // Both doors carry one, whichever way the side they point at is, and the row that
    // answers between them carries none: there the two paints are the same picture.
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

    // Which way one points: the two are the same triangle turned about
    // the mark's own middle, so the ink of the left-pointing one is
    // further right than the right-pointing one's — its point is the
    // left edge and its base the right for one, and the other way
    // round for the other.
    let mean =
        |ink: &[(i32, i32)]| ink.iter().map(|&(x, _)| x as f64).sum::<f64>() / ink.len() as f64;
    let right_ink = arrow_ink(&right, 2);
    let left_ink = arrow_ink(&left, 2);
    assert!(
        mean(&left_ink) > mean(&right_ink),
        "the left-pointing arrow's ink sits further right than the right-pointing one's"
    );
}

/// The flyout's panel is absent while the flyout is down: the
/// menu paints its own panel alone, so the room the flyout would
/// open into — the gap right of the main menu's own right edge
/// and beyond it, over the Seek row's band — holds nothing of the
/// menu, which is what a panel that is not carried is rather than
/// one painted empty. The arrow the row carries sits inside the
/// panel, not out in that room.
#[test]
fn the_flyout_s_panel_is_not_painted_while_the_flyout_is_down() {
    let (width, height) = (620i32, 300i32);

    // What is behind the menu: a flat colour the theme holds
    // nothing of, so anything of the menu is told apart from it.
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

    // The room the flyout would open into while it is down: from
    // the gap the flyout is held off the menu by — a small gap
    // right of the main menu's own right edge — to the window's
    // own right edge, over the Seek row's band, the band the
    // flyout is top-aligned with when it is up. A window the
    // flyout fits in, so the room is empty because nothing is
    // carried into it, not because there is no room for it.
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

/// A menu is painted as the theme's own panel over what is behind it:
/// the page colour, a hairline around it, a shadow under it, and the
/// rows' labels written in the ink — the same way a tool tip is drawn,
/// because a menu is the same kind of thing floating over the media.
#[test]
fn a_menu_is_painted_as_a_panel_of_the_theme_over_what_is_behind_it() {
    let (width, height) = (400i32, 300i32);

    // What is behind the menu: a flat colour the theme holds nothing
    // of, so the panel and its text are told apart from it.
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

    // The panel is the theme's own page colour, drawn over what is
    // behind it: the bottom pad is the page and opaque, not the
    // backdrop it covers. (The pad rather than the panel's middle,
    // because the middle is a row's own room, and a label's ink is
    // allowed to be there.)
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

    // Each row's label is written in the ink: somewhere in the row's
    // own band is a pixel that is neither the page nor what was behind
    // the panel, which is what a label being drawn means.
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

/// **A surface sized to the panel paints the same menu as a surface sized to the whole window.**
///
/// The caller that keeps a menu's surface between paints sizes it to the panel the menu is drawn
/// in rather than to the window it floats over, and the paint moves its labels into the surface's
/// own coordinates for it (see `paint_menu_popup_at`). The whole-window paint is the reference:
/// the two buffers agree to the byte.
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
