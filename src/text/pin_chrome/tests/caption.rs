use super::*;
// Caption width-policy seams not re-exported by `pin_chrome` (`title_room`, `title_fits`,
// `title_fits_beside_pill`, `buttons_fit`) are imported by full path: `use super::*` binds the name
// `caption` to this test module, not to `src/text/pin_chrome/caption.rs`.
use crate::text::pin_chrome::caption::{
    buttons_fit, title_fits, title_fits_beside_pill, title_room,
};

#[test]
fn a_cut_name_is_the_whole_name_where_it_fits_and_the_longest_beginning_where_it_does_not() {
    // 6 px per char via closure (not GDI) so prefix arithmetic is exact; the real-font path is
    // `a_real_font_cuts_the_name_where_the_measured_width_runs_out`.
    let mut width = |text: &str| text.chars().count() as i32 * 6;

    assert_eq!(longest_prefix_that_fits("abcdef", 24, &mut width), "abcd…");
    assert_eq!(longest_prefix_that_fits("abcdef", 30, &mut width), "abcde…");
    // No prefix fits the budget (0 or 5 < 6) -> ""; a lone ellipsis is never returned.
    assert_eq!(longest_prefix_that_fits("abcdef", 0, &mut width), "");
    assert_eq!(longest_prefix_that_fits("abcdef", 5, &mut width), "");
    // First boundary fits (6 px = one char) -> "a…".
    assert_eq!(longest_prefix_that_fits("abcdef", 6, &mut width), "a…");
    // Single-char title has no internal boundary -> "".
    assert_eq!(longest_prefix_that_fits("a", 0, &mut width), "");
}

#[test]
fn a_cut_name_is_cut_on_a_character_rather_than_inside_one() {
    // Multi-byte title: `longest_prefix_that_fits` probes only `char_indices` byte offsets, so the
    // cut stays on a char boundary ("äö…": 2 chars = 20 px <= 25, 3 chars = 30 > 25).
    let title = "äöüäöüäöü";
    let mut width = |text: &str| text.chars().count() as i32 * 10;

    let cut = longest_prefix_that_fits(title, 25, &mut width);

    assert_eq!(cut, "äö…");
    assert!(title.starts_with(cut.trim_end_matches('…')));
    assert!(cut.is_char_boundary(cut.len()));
}

/// `longest_prefix_that_fits` agrees with walking every char-boundary prefix at every budget.
/// INVARIANT: binary search assumes `width` is non-decreasing in prefix length; both `fit_title`
/// and `fit_text_with` (the caption's cut path) call this function, so the property is asserted
/// here rather than against a copy.
/// XREF: `src/text/pin_chrome/caption.rs::longest_prefix_that_fits`, `fit_title`, `fit_text_with`.
#[test]
fn the_search_agrees_with_walking_it() {
    let title = "D:\\some\\folder\\a rather long file name.txt";
    let width = |text: &str| text.chars().count() as i32 * 7;

    for budget in 0..(title.chars().count() as i32 * 7) {
        let boundaries: Vec<usize> = title
            .char_indices()
            .skip(1)
            .map(|(index, _)| index)
            .collect();

        let mut walked = 0usize;
        for &index in &boundaries {
            if width(&title[..index]) > budget {
                break;
            }
            walked = index;
        }

        let expected = if walked == 0 {
            String::new()
        } else {
            format!("{}…", &title[..walked])
        };

        assert_eq!(
            longest_prefix_that_fits(title, budget, &mut |text| width(text)),
            expected,
            "the search and the walk differ at a budget of {budget}"
        );
    }
}

/// GDI-measured cut through `fit_title` on a real `DibSurface` font: exact fit returns `title`,
/// one pixel short cuts with `…`, 1/0 px return `""`, every intermediate budget returns a prefix +
/// `…` measuring <= the budget.
/// WHY: `fit_title` shares `longest_prefix_that_fits` with the caption path (`fit_text_with`),
/// pinning the measured path rather than only synthetic widths.
/// XREF: `src/text/pin_chrome/caption.rs::fit_title`, `longest_prefix_that_fits`.
#[test]
fn a_real_font_cuts_the_name_where_the_measured_width_runs_out() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };
    let surface = DibSurface::create(600, 30).expect("a surface");
    let style = caption_style(palette.foreground);
    let title = "D:\\some\\folder\\a rather long file name.txt";

    // Exact fit returns `title` unchanged; `whole - 1` px cuts with `…` and removes >1 byte of title.
    let whole = measure_text(&surface, &style, title, 1.0);
    assert_eq!(fit_title(&surface, &style, title, whole, 1.0), title);

    let cut = fit_title(&surface, &style, title, whole - 1, 1.0);
    assert!(
        title.starts_with(cut.strip_suffix('…').unwrap_or_default()),
        "`{cut}` is not a beginning of `{title}`"
    );
    assert!(
        title.len() - cut.trim_end_matches('…').len() > 1,
        "a name one pixel too wide loses the ellipsis and at least one character to it"
    );

    // 1 px and 0 px fit no character beside the ellipsis -> "".
    assert_eq!(fit_title(&surface, &style, title, 1, 1.0), "");
    assert_eq!(fit_title(&surface, &style, title, 0, 1.0), "");

    // Every budget 1..whole: result is a prefix + optional `…`, never `title`, and measures <= budget.
    for available in 1..whole {
        let fitted = fit_title(&surface, &style, title, available, 1.0);
        assert!(
            title.starts_with(fitted.strip_suffix('…').unwrap_or(&fitted)),
            "`{fitted}` is not a beginning of `{title}`"
        );
        assert_ne!(fitted, title, "a name that does not fit was not cut");
        assert!(
            measure_text(&surface, &style, &fitted, 1.0) <= available,
            "`{fitted}` is wider than the {available} pixels it was given"
        );
    }
}

/// Every painted caption button hit-tests to its own kind at its centre and both ends.
/// INVARIANT: `paint_caption` and `button_at` both read `button_boxes`, so painted and clickable
/// geometry cannot diverge.
#[test]
fn every_button_of_a_caption_is_the_one_under_the_pointer() {
    let buttons = button_boxes(600, 30, 96, true, false);
    assert_eq!(buttons.len(), 9);

    for button in &buttons {
        let middle_x = (button.rect.left + button.rect.right) / 2;
        assert_eq!(
            button_at(middle_x, 5, 600, 30, 96, true, false),
            Some(button.kind),
            "the middle of {:?} is not on it",
            button.kind
        );
        // Box bounds are half-open (`left..right`); `right - 1` hits, one px left of the leftmost box is title.
        assert_eq!(
            button_at(button.rect.left, 0, 600, 30, 96, true, false),
            Some(button.kind)
        );
        assert_eq!(
            button_at(button.rect.right - 1, 29, 600, 30, 96, true, false),
            Some(button.kind)
        );
    }

    assert_eq!(
        button_at(buttons[0].rect.left - 1, 5, 600, 30, 96, true, false),
        None,
        "the strip to the left of the walk is the title's"
    );
}

/// `button_strip` equals the first..last `button_boxes` box as one `RECT` for all tested widths and
/// both `maximizable` values (`full_mode_offered=false`).
///
/// CONTRACT: the Explorer hook gets this single box, not the list (it cannot build a Vec in its
/// callback); a mismatch would read a caption-button press as a press on the listing behind it.
/// XREF: `src/text/pin_chrome/caption.rs::button_strip`, `button_boxes`;
/// `src/ui/preview_window.rs::publish_pin_button_boxes`; `src/app/seam.rs::pin_button_covers`.
#[test]
fn the_strip_a_press_is_answered_by_is_the_buttons_the_caption_carries() {
    for width in [0, 40, 200, 600, 3_000] {
        for maximizable in [false, true] {
            let buttons = button_boxes(width, 30, 96, maximizable, false);
            let strip = button_strip(width, 30, 96, maximizable, false);

            assert_eq!(
                strip,
                buttons
                    .first()
                    .zip(buttons.last())
                    .map(|(first, last)| RECT {
                        left: first.rect.left,
                        top: 0,
                        right: last.rect.right,
                        bottom: 30,
                    }),
                "a strip {width} wide is not the buttons it carries"
            );
        }
    }
}

/// A 200 px caption (96 dpi, 4 slots of 46 px) keeps only the `caption_button_kinds(true, false)`
/// suffix `Detach, Minimize, Maximize, Close`: `Previous`, `Next`, `OpenWith`, `OpenWithList`,
/// `AlwaysOnTop` drop from the left; `Close` keeps the right edge.
#[test]
fn a_caption_narrower_than_its_own_walk_keeps_the_window_s_buttons() {
    let narrow = button_boxes(200, 30, 96, true, false);

    // 46 logical px per button (`BUTTON_PIXELS`), never shrunk: 200 / 46 = 4 slots -> suffix
    // `[Detach, Minimize, Maximize, Close]` from `button_boxes`.
    assert_eq!(narrow.len(), 4);
    assert_eq!(narrow[0].kind, CaptionButton::Detach);
    assert_eq!(narrow[1].kind, CaptionButton::Minimize);
    assert_eq!(narrow[2].kind, CaptionButton::Maximize);
    assert_eq!(narrow[3].kind, CaptionButton::Close);
    assert_eq!(narrow[3].rect.right, 200);

    // `button_at` reads the same boxes, so pointer and painter agree.
    for button in &narrow {
        assert_eq!(
            button_at(button.rect.left + 1, 5, 200, 30, 96, true, false),
            Some(button.kind)
        );
    }
    assert_eq!(button_at(0, 5, 200, 30, 96, true, false), None);
    for kind in [
        CaptionButton::Previous,
        CaptionButton::Next,
        CaptionButton::OpenWith,
        CaptionButton::OpenWithList,
    ] {
        assert!(
            narrow.iter().all(|button| button.kind != kind),
            "a caption too narrow for the walk does not carry {kind:?}"
        );
    }
}

/// Document caption (`full_mode_offered=true`) carries `FullMode` immediately left of `OpenWith`;
/// non-document captions keep the 9-kind row without it.
#[test]
fn a_document_caption_carries_full_mode_left_of_open_with() {
    let buttons = button_boxes(600, 30, 96, true, true);
    let kinds: Vec<CaptionButton> = buttons.iter().map(|button| button.kind).collect();
    assert_eq!(
        kinds,
        [
            CaptionButton::Previous,
            CaptionButton::Next,
            CaptionButton::FullMode,
            CaptionButton::OpenWith,
            CaptionButton::OpenWithList,
            CaptionButton::AlwaysOnTop,
            CaptionButton::Detach,
            CaptionButton::Minimize,
            CaptionButton::Maximize,
            CaptionButton::Close,
        ],
        "a document's caption lists Full Mode to the left of Open With"
    );

    // `FullMode` hit-tests to its own box at the row position; without a document kind it is absent.
    let full_mode = buttons
        .iter()
        .find(|button| button.kind == CaptionButton::FullMode)
        .expect("a document caption carries Full Mode");
    assert_eq!(
        button_at(
            (full_mode.rect.left + full_mode.rect.right) / 2,
            (full_mode.rect.top + full_mode.rect.bottom) / 2,
            600,
            30,
            96,
            true,
            true,
        ),
        Some(CaptionButton::FullMode)
    );
    let without = button_boxes(600, 30, 96, true, false);
    assert_eq!(
        without.len(),
        9,
        "a kind with no full mode carries nine buttons"
    );
    assert!(
        without
            .iter()
            .all(|button| button.kind != CaptionButton::FullMode),
        "and no Full Mode button on any other kind"
    );

    // Left-edge narrowing: at 8 slots `FullMode` survives (walk dropped first); at 7 slots it is gone
    // before `OpenWith` stays. Non-maximizable drops `Maximize`: 9 kinds with full mode, 8 without.
    let eight = button_boxes(8 * 46, 30, 96, true, true);
    assert_eq!(eight.len(), 8);
    assert_eq!(eight[0].kind, CaptionButton::FullMode);
    let seven = button_boxes(7 * 46, 30, 96, true, true);
    assert_eq!(seven.len(), 7);
    assert_eq!(seven[0].kind, CaptionButton::OpenWith);
    assert!(
        seven
            .iter()
            .all(|button| button.kind != CaptionButton::FullMode),
        "Full Mode drops before Open With, from the left end of the row"
    );
    assert_eq!(button_boxes(600, 30, 96, false, true).len(), 9);
    assert_eq!(button_boxes(600, 30, 96, false, false).len(), 8);
}

/// `FullMode` state ink matches `AlwaysOnTop`: `Some(true)` uses `palette.number` on a persistent
/// `palette.hover(0.10)` wash (hovered: `palette.lit(number)` + `hover(0.15)`); `Some(false)` at rest
/// uses `palette.faded()`, hovered `palette.foreground` + `hover(0.10)`.
/// XREF: `src/text/pin_chrome/caption.rs::paint_button`, `src/text/pin_chrome/primitives.rs::ChromePalette`.
#[test]
fn full_mode_is_highlighted_like_always_on_top() {
    let palette = ChromePalette {
        background: [40, 44, 52],
        foreground: [171, 178, 191],
        accent: [97, 175, 239],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    let (width, height) = (10 * 46, 30);
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");

    let strip = |detachable: bool,
                 full_mode: Option<bool>,
                 hovered: Option<CaptionButton>,
                 pressed: Option<CaptionButton>| {
        let caption = Caption {
            detail: "",
            title: "report.docx",
            read_only: false,
            maximized: false,
            maximizable: true,
            detachable,
            always_on_top: false,
            full_mode,
            hovered,
            pressed,
            loading: None,
        };
        paint_caption(&surface, &palette, &caption, 96);
        surface.pixels().to_vec()
    };

    let box_ = button_boxes(width, height, 96, true, true)
        .into_iter()
        .find(|button| button.kind == CaptionButton::FullMode)
        .expect("a document caption carries Full Mode");
    let inks = |painted: &[u8]| {
        let mut seen: Vec<[u8; 3]> = Vec::new();
        for y in box_.rect.top..box_.rect.bottom {
            for x in box_.rect.left..box_.rect.right {
                let index = (y as usize * width as usize + x as usize) * 4;
                let pixel = [painted[index + 2], painted[index + 1], painted[index]];
                if !seen.contains(&pixel) {
                    seen.push(pixel);
                }
            }
        }
        seen
    };

    // `Some(true)`: number ink on hover(0.10) rest wash; hovered uses lit(number) on hover(0.15).
    let active = inks(&strip(true, Some(true), None, None));
    assert!(active.contains(&palette.number));
    assert!(active.contains(&palette.hover(0.10)));
    assert!(!active.contains(&palette.foreground));
    assert!(!active.contains(&palette.faded()));

    let held = inks(&strip(
        true,
        Some(true),
        Some(CaptionButton::FullMode),
        None,
    ));
    assert!(held.contains(&palette.lit(palette.number)));
    assert!(held.contains(&palette.hover(0.15)));

    // `Some(false)`: faded at rest; hovered uses foreground ink + hover(0.10), never number.
    let off = inks(&strip(true, Some(false), None, None));
    assert!(off.contains(&palette.faded()));
    assert!(!off.contains(&palette.number));

    let hovered = inks(&strip(
        true,
        Some(false),
        Some(CaptionButton::FullMode),
        None,
    ));
    assert!(hovered.contains(&palette.foreground));
    assert!(hovered.contains(&palette.hover(0.10)));
    assert!(!hovered.contains(&palette.number));

    // Detached (`detachable=false`): `FullMode` stays offered (its process repins via
    // `switch_document_mode`); `Detach` ignores hover (same number ink + hover(0.10) under pointer).
    let detached = strip(false, Some(true), None, None);
    let pointed = strip(false, Some(true), Some(CaptionButton::FullMode), None);
    assert_ne!(
        detached, pointed,
        "a pointer on the mode toggle of a detached window lights it like any other pin's"
    );
    let detached_off = strip(false, Some(false), None, None);
    let detached_off_pointed = strip(false, Some(false), Some(CaptionButton::FullMode), None);
    assert_ne!(
        detached_off, detached_off_pointed,
        "and a normal-mode detached window's toggle lights under the hand too"
    );
    assert_eq!(
        detached,
        strip(false, Some(true), Some(CaptionButton::Detach), None),
        "while a detached window's own Detach box answers no pointer"
    );
}

/// Buttons drop one at a time from the left end of `caption_button_kinds` (`Previous` first,
/// `Close` last) as `width / button` capacity shrinks; `Close` is kept longest.
///
/// Widths bracket each `k * 46` step (`k = 9..1`, plus 0) so double-drop or wrong-order bugs fail at
/// the exact boundary.
#[test]
fn a_caption_gives_up_its_buttons_one_at_a_time_from_the_left() {
    const ORDER: [CaptionButton; 9] = [
        CaptionButton::Previous,
        CaptionButton::Next,
        CaptionButton::OpenWith,
        CaptionButton::OpenWithList,
        CaptionButton::AlwaysOnTop,
        CaptionButton::Detach,
        CaptionButton::Minimize,
        CaptionButton::Maximize,
        CaptionButton::Close,
    ];

    let boundaries = [
        (9 * 46, 9),
        (9 * 46 - 1, 8),
        (8 * 46, 8),
        (8 * 46 - 1, 7),
        (7 * 46, 7),
        (7 * 46 - 1, 6),
        (6 * 46, 6),
        (6 * 46 - 1, 5),
        (5 * 46, 5),
        (5 * 46 - 1, 4),
        (4 * 46, 4),
        (4 * 46 - 1, 3),
        (3 * 46, 3),
        (3 * 46 - 1, 2),
        (2 * 46, 2),
        (2 * 46 - 1, 1),
        (46, 1),
        (45, 0),
        (1, 0),
    ];
    for (width, kept) in boundaries {
        let boxes = button_boxes(width, 30, 96, true, false);
        assert_eq!(
            boxes.iter().map(|button| button.kind).collect::<Vec<_>>(),
            ORDER[ORDER.len() - kept..],
            "a caption {width} wide carries {kept} buttons, taken from the right"
        );
        assert_eq!(buttons_fit(width, 96, true, false), kept == ORDER.len());

        // `Close` is last and flush to `width`; surviving boxes abut with no gap and remain 46 px wide.
        assert_eq!(
            boxes.last().map(|button| (button.kind, button.rect.right)),
            (kept > 0).then_some((CaptionButton::Close, width)),
            "close is the last button and the right edge of the strip, at width {width}"
        );
        for pair in boxes.windows(2) {
            assert_eq!(pair[0].rect.right, pair[1].rect.left, "no gap at {width}");
            assert_eq!(
                pair[1].rect.right - pair[1].rect.left,
                46,
                "no shrinking at {width}"
            );
        }
    }
}

/// A caption narrower than one button (`width = 30 < 46`) still paints its bar: background on rows
/// `0..height - 1`, `palette.hover(0.18)` hairline on the bottom row, no buttons or title.
/// WHY: `caption_fits` stays true for any `width > 0`, so dragging narrow never blanks the strip.
#[test]
fn a_caption_too_narrow_for_close_still_paints_its_bar() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };
    let (width, height) = (30u32, 30u32);
    assert!(
        button_boxes(width as i32, height as i32, 96, true, false).is_empty(),
        "a caption narrower than one button has none"
    );

    let surface = DibSurface::create(width, height).expect("a surface");
    let caption = Caption {
        detachable: true,
        detail: "",
        title: "notes.txt",
        read_only: false,
        maximized: false,
        maximizable: true,
        always_on_top: true,
        full_mode: None,
        hovered: None,
        pressed: None,
        loading: None,
    };
    paint_caption(&surface, &palette, &caption, 96);

    // Surface pixels are BGRA; `at` returns RGB by swapping the outer bytes.
    let pixels = surface.pixels();
    let at = |x: u32, y: u32| {
        let index = (y as usize * width as usize + x as usize) * 4;
        [pixels[index + 2], pixels[index + 1], pixels[index]]
    };
    let hairline = palette.hover(0.18);
    for y in 0..height - 1 {
        for x in 0..width {
            assert_eq!(
                at(x, y),
                palette.background,
                "the bar is its own background at {x},{y}"
            );
        }
    }
    for x in 0..width {
        assert_eq!(
            at(x, height - 1),
            hairline,
            "and its hairline runs the whole of the bottom row, at {x}"
        );
    }
}

/// `title_fits` requires `buttons_fit`, so a caption that dropped any button draws no title at all.
/// WHY: buttons re-pack from the right while dragging; a title beside a shrinking row would move
/// buttons under a hand reaching for one.
/// XREF: `src/text/pin_chrome/caption.rs::title_fits`, `buttons_fit`.
#[test]
fn a_name_is_not_said_beside_buttons_a_caption_has_given_up() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };
    let strip = |width: u32, title: &str| {
        let surface = DibSurface::create(width, 30).expect("a surface");
        let caption = Caption {
            detachable: true,
            detail: "",
            title,
            read_only: false,
            maximized: false,
            maximizable: true,
            always_on_top: true,
            full_mode: None,
            hovered: None,
            pressed: None,
            loading: None,
        };
        paint_caption(&surface, &palette, &caption, 96);
        surface.pixels()
    };

    // 240 px: 5 of 9 buttons fit -> `buttons_fit` and `title_fits` false; strip identical with/without title.
    assert!(
        !buttons_fit(240, 96, true, false) && !title_fits(240, 96, true, false),
        "a caption with buttons missing has given the name up"
    );
    assert_eq!(
        strip(240, "notes.txt"),
        strip(240, ""),
        "a strip with buttons missing painted a name beside them"
    );

    // 520 px: all 9 buttons + 82 px title room -> title drawn, strips differ.
    assert!(
        buttons_fit(520, 96, true, false) && title_fits(520, 96, true, false),
        "a caption with every button has room for a name beside them"
    );
    assert_ne!(
        strip(520, "notes.txt"),
        strip(520, ""),
        "a whole caption did not paint the name it had room for"
    );

    // Loop 1..1200: invariant `title_fits => buttons_fit`.
    for width in 1..1200 {
        assert!(
            !(title_fits(width, 96, true, false) && !buttons_fit(width, 96, true, false)),
            "a caption {width} wide gave the name room beside buttons it had given up"
        );
    }
}

/// Loading arc: `paint_loading_arc` draws at the left of the strip while `Caption::loading` is
/// `Some`; `caption_text_layout` shifts the title run right by `spinner_inset` (2 * reach + gap).
/// XREF: `src/text/pin_chrome/caption.rs::paint_loading_arc`, `spinner_inset`, `Caption::loading`;
/// band arc is skipped when `the_document_holds_the_band` (document pin in Full Mode;
/// `src/ui/preview_window/paint.rs::render_pinned_preview_at`).
#[test]
fn a_loading_arc_stands_left_of_the_name_and_pushes_it_right() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };
    let (width, height) = (520u32, 30u32);
    let strip = |loading: Option<f32>| {
        let surface = DibSurface::create(width, height).expect("a surface");
        let caption = Caption {
            detachable: true,
            detail: "",
            title: "notes.txt",
            read_only: false,
            maximized: false,
            maximizable: true,
            always_on_top: true,
            full_mode: None,
            hovered: None,
            pressed: None,
            loading,
        };
        paint_caption(&surface, &palette, &caption, 96);
        surface.pixels()
    };
    let idle = strip(None);
    let waiting = strip(Some(0.7));

    let at = |pixels: &[u8], x: u32, y: u32| {
        let index = (y as usize * width as usize + x as usize) * 4;
        [pixels[index + 2], pixels[index + 1], pixels[index]]
    };
    let ink = |pixels: &[u8], x: u32, y: u32| at(pixels, x, y) != palette.background;

    // Any arc ink in the left margin (x 0..48, y 3..27) absent from the idle strip.
    let arc_drawn =
        (0..48).any(|x| (3..height - 3).any(|y| ink(&waiting, x, y) && !ink(&idle, x, y)));
    assert!(
        arc_drawn,
        "a wait up drew its arc at the left of the caption"
    );

    // Idle title pixels (x 0..120, y 3..27) now background while waiting: title run starts at
    // `padding + spinner_inset` = 12 + 30 = 42 px at 96 dpi (arc box spans x 12..36).
    let pushed = (0..120)
        .filter_map(|x| (3..height - 3).find(|&y| ink(&idle, x, y)).map(|y| (x, y)))
        .filter(|&(x, y)| !ink(&waiting, x, y))
        .count();
    assert!(
        pushed > 10,
        "the name was pushed right clear of the arc ({pushed} glyph pixels vacated)"
    );

    // Title ink still present right of the arc (x 40..240, y 3..27).
    let name_still_said = (40..240).any(|x| (3..height - 3).any(|y| ink(&waiting, x, y)));
    assert!(name_still_said, "and the name is still said beside the arc");
}

/// Non-maximizable caption (`maximizable=false`, e.g. sound card `PinFrame::None`): `Maximize` is
/// absent (8 kinds); `Close` keeps its rect, `Minimize` slides into the old `Maximize` slot, and the
/// pin buttons shift right with the packed-right group.
#[test]
fn a_caption_without_a_maximize_keeps_the_close_button_where_it_was() {
    let three = button_boxes(600, 30, 96, true, false);
    let two = button_boxes(600, 30, 96, false, false);

    assert_eq!(two.len(), 8);
    assert_eq!(two[0].kind, CaptionButton::Previous);
    assert_eq!(two[1].kind, CaptionButton::Next);
    assert_eq!(two[2].kind, CaptionButton::OpenWith);
    assert_eq!(two[3].kind, CaptionButton::OpenWithList);
    assert_eq!(two[4].kind, CaptionButton::AlwaysOnTop);
    assert_eq!(two[5].kind, CaptionButton::Detach);
    assert_eq!(two[6].kind, CaptionButton::Minimize);
    assert_eq!(two[7].kind, CaptionButton::Close);

    let close = three
        .iter()
        .find(|button| button.kind == CaptionButton::Close)
        .expect("a close button")
        .rect;
    let minimize = three
        .iter()
        .find(|button| button.kind == CaptionButton::Minimize)
        .expect("a minimize button")
        .rect;

    assert_eq!(two[7].rect.left, close.left);
    assert_eq!(two[7].rect.right, close.right);
    assert_eq!(two[6].rect.right, two[7].rect.left);
    assert_eq!(two[5].rect.right, two[6].rect.left);
    assert_eq!(
        two[6].rect.right - two[6].rect.left,
        minimize.right - minimize.left
    );

    // Old `Maximize` slot now hit-tests as `Minimize` when `maximizable=false` and as `Maximize` when true.
    let maximize = three
        .iter()
        .find(|button| button.kind == CaptionButton::Maximize)
        .expect("a maximize button")
        .rect;
    assert_eq!(
        button_at(maximize.left + 1, 5, 600, 30, 96, false, false),
        Some(CaptionButton::Minimize)
    );
    assert_eq!(
        button_at(maximize.left + 1, 5, 600, 30, 96, true, false),
        Some(CaptionButton::Maximize)
    );
}

/// `paint_caption` output is opaque everywhere (`alpha == 255`), with or without a title.
/// GOTCHA: GDI text writes RGB only and leaves alpha 0; the strip is carried to a layered window
/// with `UpdateLayeredWindow` + `AC_SRC_ALPHA` (`src/ui/preview_window/pin_chrome_strips.rs::paint_a_strip`),
/// so alpha 0 would punch holes; `RunPainter` also fills the whole run rect background, making holes
/// boxes. `caption::paint_caption` seals alpha to 255 after the last GDI call.
/// GOTCHA: `DibSurface::pixels()` ORs alpha to 255 on its copy, so this test reads raw `surface.bits()`.
#[test]
fn a_caption_is_opaque_everywhere_it_is_painted() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };
    let width = 600u32;
    // 30 px at 96 dpi matches `pinned_caption_height(96, None)` = logical `PIN_CAPTION_PIXELS`
    // (`src/ui/preview_window/pin_model.rs::pinned_caption_height`,
    // `src/ui/preview_window/pin_chrome_layout.rs::PIN_CAPTION_PIXELS`).
    let height = 30u32;
    let surface = DibSurface::create(width, height).expect("a surface");

    // With and without a title: an empty strip alone would not prove painted text keeps opacity.
    for title in ["picture.png", ""] {
        let caption = Caption {
            detachable: true,
            detail: "",
            title,
            read_only: false,
            maximized: false,
            maximizable: true,
            always_on_top: true,
            full_mode: None,
            hovered: Some(CaptionButton::OpenWith),
            pressed: None,
            loading: None,
        };
        paint_caption(&surface, &palette, &caption, 96);

        let pixels = unsafe {
            std::slice::from_raw_parts(surface.bits(), width as usize * height as usize * 4)
        };
        let transparent = pixels
            .as_chunks::<4>()
            .0
            .iter()
            .filter(|pixel| pixel[3] != 255)
            .count();
        assert_eq!(
            transparent, 0,
            "a caption is opaque wherever it is painted, and {transparent} of its pixels were not"
        );
    }
}

/// `paint_caption` cache: same inputs return identical bytes; each changed input must produce a
/// different strip (`CaptionStrip::painted_from` key).
///
/// CONTRACT: cache must miss on every painted-input change (stale title/hover would show with no
/// other symptom). Each case (except the pressed case, which also clears `hovered` from
/// `Some(OpenWith)`) resets the cache to the base strip, then paints one changed caption once;
/// `read_only` and `loading` are cache-keyed but not exercised here.
/// XREF: `src/text/pin_chrome/caption.rs::CaptionStrip::painted_from`.
#[test]
fn a_caption_is_repainted_when_anything_it_is_drawn_from_changes() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };
    let dark = ChromePalette {
        background: [30, 30, 30],
        foreground: [220, 220, 220],
        accent: [10, 140, 240],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    // Short title (`Readme.md`) drawn whole at 760 px; a cut title would look identical across files
    // and hide a stale cache.
    let caption = Caption {
        detachable: true,
        detail: "4:3",
        title: "Readme.md",
        read_only: false,
        maximized: false,
        maximizable: true,
        always_on_top: true,
        full_mode: None,
        hovered: Some(CaptionButton::OpenWith),
        pressed: None,
        loading: None,
    };
    // 760 px at 96 dpi leaves 322 px title room: title and detail ("4:3") both drawn whole, so a
    // change to either alters the strip.
    let surface = DibSurface::create(760, 30).expect("a surface");

    let strip = |palette: &ChromePalette, caption: &Caption, dpi: u32| {
        paint_caption(&surface, palette, caption, dpi);
        surface.pixels()
    };

    let first = strip(&palette, &caption, 96);
    // Cache hit: same inputs painted twice must return byte-identical pixels.
    assert_eq!(
        strip(&palette, &caption, 96),
        first,
        "the same caption asked for twice is not the strip it was"
    );

    // Each entry changes one (or more listed) caption/palette/dpi input relative to the base, then
    // must produce a strip different from `first`.
    let changed = [
        (
            "another file",
            &palette,
            &Caption {
                detail: "4:3",
                title: "Cargo.toml",
                ..caption
            },
            96,
        ),
        (
            "another run of facts",
            &palette,
            &Caption {
                detail: "1:1",
                ..caption
            },
            96,
        ),
        (
            "the facts given up",
            &palette,
            &Caption {
                detail: "",
                ..caption
            },
            96,
        ),
        (
            "the hovered button left",
            &palette,
            &Caption {
                hovered: None,
                ..caption
            },
            96,
        ),
        (
            "the pressed button arrived",
            &palette,
            &Caption {
                hovered: None,
                pressed: Some(CaptionButton::Close),
                ..caption
            },
            96,
        ),
        (
            "a close button is washed red and another one is not",
            &palette,
            &Caption {
                hovered: Some(CaptionButton::Close),
                ..caption
            },
            96,
        ),
        (
            "a window with a maximum to go to and one without",
            &palette,
            &Caption {
                maximizable: false,
                ..caption
            },
            96,
        ),
        (
            "a maximized window draws a restore pair and an ordinary one does not",
            &palette,
            &Caption {
                maximized: true,
                ..caption
            },
            96,
        ),
        (
            "always on top toggled",
            &palette,
            &Caption {
                always_on_top: false,
                full_mode: None,
                ..caption
            },
            96,
        ),
        (
            "a document caption's full mode button appears",
            &palette,
            &Caption {
                full_mode: Some(true),
                ..caption
            },
            96,
        ),
        (
            "the detach given up, which is a mark drawn faded",
            &palette,
            &Caption {
                detachable: false,
                ..caption
            },
            96,
        ),
        ("another display's scale", &palette, &caption, 144),
        ("another theme", &dark, &caption, 96),
    ];
    for (what, other_palette, other_caption, other_dpi) in changed {
        // Reset cache to the base strip first; the next paint differs only in this case's fields.
        assert_eq!(
            strip(&palette, &caption, 96),
            first,
            "{what}: the base moved"
        );
        assert_ne!(
            strip(other_palette, other_caption, other_dpi),
            first,
            "`{what}` painted the caption that was already there"
        );
    }

    // Width is in the cache key: 1200 px differs (buttons right-anchored, title left-anchored).
    let wide = DibSurface::create(1200, 30).expect("a surface");
    paint_caption(&wide, &palette, &caption, 96);
    assert_ne!(
        wide.pixels(),
        first,
        "a resized window painted the strip of the width it had"
    );
}

/// Writes review PNGs of every caption glyph at 96 and 192 dpi side by side in one strip
/// (`scratch("caption-glyphs")`).
/// Checks per-row consistency: ink centre within ±1 px of button centre, walk chevrons exactly
/// `glyph + 1` square, non-minimize mark heights within 2 rows, and always-on-top/full-mode/open-with
/// matching maximize/close ink rows.
#[test]
fn draws_the_caption_glyphs() {
    let dir = scratch("caption-glyphs");
    // Opaque light bar under dark ink so the blue-channel < 128 test below detects heavy ink
    // coverage; a black buffer with black ink would show nothing.
    let bar = [250u8, 250, 250];
    let glyph_ink = [56u8, 58, 66];
    let marks = [
        ("previous", CaptionButton::Previous, false),
        ("next", CaptionButton::Next, false),
        ("full-mode", CaptionButton::FullMode, false),
        ("open-with", CaptionButton::OpenWith, false),
        ("open-with-list", CaptionButton::OpenWithList, false),
        ("always-on-top", CaptionButton::AlwaysOnTop, false),
        ("detach", CaptionButton::Detach, false),
        ("minimize", CaptionButton::Minimize, false),
        ("maximize", CaptionButton::Maximize, false),
        ("restore", CaptionButton::Maximize, true),
        ("close", CaptionButton::Close, false),
    ];

    for (dpi, tag) in [(96u32, "96dpi"), (192u32, "192dpi")] {
        let scale = dpi as f32 / 96.0;
        let side = text_paint::scaled(BUTTON_PIXELS as i32, scale).max(1);
        let height = side as u32;
        let width = (side * marks.len() as i32) as u32;
        let mut out = image_buffer(width, height);
        let mut sizes: Vec<(&str, i32, i32, i32, i32)> = Vec::new();

        for (index, (name, kind, maximized)) in marks.iter().enumerate() {
            let surface = DibSurface::create(side as u32, height).expect("a surface");
            // Fill the cell opaque with `bar` (BGRA swap) through raw bits; unpainted columns read as bar.
            let filled = unsafe {
                std::slice::from_raw_parts_mut(surface.bits(), 4 * side as usize * height as usize)
            };
            for pixel in filled.as_chunks_mut::<4>().0 {
                pixel[0] = bar[2];
                pixel[1] = bar[1];
                pixel[2] = bar[0];
                pixel[3] = 255;
            }

            paint_glyph(
                &surface,
                CaptionButtonBox {
                    kind: *kind,
                    rect: RECT {
                        left: 0,
                        top: 0,
                        right: side,
                        bottom: side,
                    },
                },
                *maximized,
                glyph_ink,
                scale,
            );

            let painted = surface.pixels();
            let ink = |x: usize, y: usize| painted[(y * side as usize + x) * 4] < 128;

            // Ink bounding box: min/max x and y over pixels where blue < 128.
            let mut low = (i32::MAX, i32::MAX);
            let mut high = (i32::MIN, i32::MIN);
            for y in 0..height as usize {
                for x in 0..side as usize {
                    if !ink(x, y) {
                        continue;
                    }
                    low = (low.0.min(x as i32), low.1.min(y as i32));
                    high = (high.0.max(x as i32), high.1.max(y as i32));
                }
            }
            assert!(
                low.0 > i32::MIN && high.0 > i32::MIN,
                "{name} drew nothing at all at {tag}"
            );

            // Ink bounding-box centre must sit within ±1 px of (`side / 2`, `side / 2`); 2+ px off fails.
            let middle = side / 2;
            let (across, down) = ((low.0 + high.0) / 2 - middle, (low.1 + high.1) / 2 - middle);
            assert!(
                across.abs() <= 1 && down.abs() <= 1,
                "{tag} {name} is {across}px across and {down}px down from the middle of its button"
            );

            // Record `(name, tall, wide, top, bottom)` for the row assertions and println below;
            // minimize is excluded later because it is a bar, not a square mark.
            let (tall, wide) = (high.1 - low.1 + 1, high.0 - low.0 + 1);
            sizes.push((*name, tall, wide, low.1, high.1));

            println!(
                "{tag:>6} {name:<9} x {}..={} y {}..={} ({}x{})",
                low.0,
                high.0,
                low.1,
                high.1,
                high.0 - low.0 + 1,
                high.1 - low.1 + 1
            );

            let at = (index as u32) * side as u32;
            blit_cell(&mut out, width, height, &painted, side as u32, at);
        }

        // Walk chevrons (previous/next) must measure `glyph + 1` px on both axes at 96/192 dpi
        // (`glyph = scaled(GLYPH_PIXELS, scale).max(6)` = 10/20, the span `paint_glyph` passes to
        // `draw_chevron`).
        // GOTCHA: the close cross is not the yardstick: `draw_cross` stroke segments extend beyond
        // the square (any-alpha box ~23 px vs 21 at 192 dpi), while `draw_chevron` stops each arm
        // half a stroke short of the vertex to stay at `glyph + 1`.
        let glyph = text_paint::scaled(GLYPH_PIXELS as i32, scale).max(6);
        let square = glyph + 1;
        for (name, tall, wide, ..) in &sizes {
            if *name != "previous" && *name != "next" {
                continue;
            }
            assert_eq!(
                (*tall, *wide),
                (square, square),
                "{tag} {name} is {tall}x{wide} beside the {square}x{square} a glyph is asked for"
            );
        }

        // Non-minimize marks' ink heights must span <= 2 rows. Minimize is excluded: a bar, 1 px at
        // 96 dpi / `round(GLYPH_STROKE_PIXELS * scale)` = 3 px at 192 dpi.
        let heights = sizes
            .iter()
            .filter(|(name, ..)| *name != "minimize")
            .map(|(_, tall, ..)| *tall);
        let tallest = heights.clone().max().unwrap_or_default();
        let smallest = heights.min().unwrap_or_default();
        assert!(
            tallest - smallest <= 2,
            "{tag} the row runs from {smallest} to {tallest} rows tall"
        );

        // always-on-top, full-mode and open-with must have identical (top, bottom) ink rows to both
        // maximize and close (same glyph square); a mark fitted to a smaller square fails here.
        let rows = |name: &str| {
            let (_, _, _, top, bottom) = sizes
                .iter()
                .find(|(each, ..)| *each == name)
                .unwrap_or_else(|| panic!("{tag} has no {name}"));
            (*top, *bottom)
        };
        for mark in ["always-on-top", "full-mode", "open-with"] {
            let mark_rows = rows(mark);
            for beside in ["maximize", "close"] {
                assert_eq!(
                    mark_rows,
                    rows(beside),
                    "{tag} {mark} runs {mark_rows:?} beside {beside}'s {:?}",
                    rows(beside)
                );
            }
        }

        let path = dir.join(format!("caption-glyphs-{tag}.png"));
        write_png(path.clone(), &out, width, height);
        println!("{}", path.display());
    }
}

/// Both Lucide marks (`OpenWith` ExternalLink, `FullMode` FileText) fill the caption glyph square
/// at 96/120/144/168/192/240 dpi: top/bottom inked rows equal `Maximize`'s, solid ink on those rows,
/// no ink pixel above/below. ExternalLink's ink is square (matches `Maximize` columns too); FileText
/// keeps Lucide's taller-than-wide page proportions, centered in the square's columns.
/// XREF: `src/text/pin_chrome/lucide.rs::draw`, `src/text/pin_chrome/caption.rs::paint_glyph`.
#[test]
fn lucide_marks_stand_on_the_maximize_rows_at_every_display_scale() {
    let bar = [250u8, 250, 250];
    let ink = [56u8, 58, 66];

    for dpi in [96u32, 120, 144, 168, 192, 240] {
        let scale = dpi as f32 / 96.0;
        let side = text_paint::scaled(BUTTON_PIXELS as i32, scale).max(1);
        let bounds = |kind: CaptionButton| {
            let surface = DibSurface::create(side as u32, side as u32).expect("a surface");
            let filled = unsafe {
                std::slice::from_raw_parts_mut(surface.bits(), 4 * side as usize * side as usize)
            };
            for pixel in filled.as_chunks_mut::<4>().0 {
                pixel[0] = bar[2];
                pixel[1] = bar[1];
                pixel[2] = bar[0];
                pixel[3] = 255;
            }
            paint_glyph(
                &surface,
                CaptionButtonBox {
                    kind,
                    rect: RECT {
                        left: 0,
                        top: 0,
                        right: side,
                        bottom: side,
                    },
                },
                false,
                ink,
                scale,
            );
            let painted = surface.pixels();
            let mut low = (i32::MAX, i32::MAX);
            let mut high = (i32::MIN, i32::MIN);
            let mut solid_low = (i32::MAX, i32::MAX);
            let mut solid_high = (i32::MIN, i32::MIN);
            let mut partial = 0usize;
            for (x, y) in (0..side as usize).flat_map(|y| (0..side as usize).map(move |x| (x, y))) {
                let pixel = painted[(y * side as usize + x) * 4];
                if pixel != bar[2] {
                    low = (low.0.min(x as i32), low.1.min(y as i32));
                    high = (high.0.max(x as i32), high.1.max(y as i32));
                    if pixel == ink[2] {
                        solid_low = (solid_low.0.min(x as i32), solid_low.1.min(y as i32));
                        solid_high = (solid_high.0.max(x as i32), solid_high.1.max(y as i32));
                    } else {
                        partial += 1;
                    }
                }
            }
            (
                low.0,
                low.1,
                high.0,
                high.1,
                solid_low.0,
                solid_low.1,
                solid_high.0,
                solid_high.1,
                partial,
            )
        };

        let maximize = bounds(CaptionButton::Maximize);
        let link = bounds(CaptionButton::OpenWith);
        let page = bounds(CaptionButton::FullMode);

        for (name, mark) in [("OpenWith", link), ("FullMode", page)] {
            assert_eq!(
                (mark.1, mark.3),
                (maximize.1, maximize.3),
                "{dpi}dpi {name} rows {mark:?} differ from maximize's {maximize:?}"
            );
            assert!(
                mark.0 >= maximize.0 && mark.2 <= maximize.2,
                "{dpi}dpi {name} columns {mark:?} spill past maximize's {maximize:?}"
            );
            assert_eq!(
                (mark.5, mark.7),
                (maximize.5, maximize.7),
                "{dpi}dpi {name} has no solid ink on the maximize box's top and bottom rows"
            );
            assert!(
                mark.8 > 0,
                "{dpi}dpi {name} is a stroked mark with partial pixels"
            );
        }

        // ExternalLink columns equal maximize's: square ink fills the glyph square on both axes.
        assert_eq!(
            (link.0, link.2),
            (maximize.0, maximize.2),
            "{dpi}dpi the external link's columns {link:?} differ from maximize's {maximize:?}"
        );

        // FileText is a page: taller than wide (`page_wide < page_tall`), centred on the square's
        // columns (sum difference <= 1), top/bottom already asserted equal to maximize's rows.
        let (page_wide, page_tall) = (page.2 - page.0, page.3 - page.1);
        assert!(
            page_wide < page_tall,
            "{dpi}dpi the document is {page_wide}x{page_tall}, no longer a taller page"
        );
        assert!(
            (page.0 + page.2 - maximize.0 - maximize.2).abs() <= 1,
            "{dpi}dpi the document's columns {page:?} are off the square's center {maximize:?}"
        );
    }
}

/// Both walk buttons are chevrons, Previous pointing left and Next right: mirrored shapes, `span + 1`
/// rows tall, one ink row at the pointing vertex and two at the open end.
///
/// A wrong-handed or cross-shaped mark fails these shapes; ink is counted by threshold (`blue < 128`
/// over white-to-black, i.e. coverage > ~0.5) because the anti-aliased arms are mostly partial
/// coverage and counting fully inked pixels would miss them.
/// XREF: `src/text/pin_chrome/primitives.rs::draw_chevron`.
#[test]
fn the_two_walk_buttons_are_chevrons_pointing_opposite_ways() {
    // W = H = 24 gives margin around the 11-px glyph (centre 12, span 10) so vertex and open end are not clipped.
    const W: i32 = 24;
    const H: i32 = 24;
    let span = 10;
    let ink = [0u8, 0, 0];

    // Rows in column `x` where blue < 128 (white bar -> black ink: counts coverage > ~0.5); buffer
    // pre-filled white so blank columns read as blank.
    fn drawn(buffer: &[u8], x: i32) -> Vec<i32> {
        (0..H)
            .filter(|y| buffer[((*y * W + x) * 4) as usize] < 128)
            .collect()
    }

    let mut left = vec![255u8; (W * H * 4) as usize];
    draw_chevron(&mut left, W, 12, 12, span, 1.0, ink, false);
    let mut right = vec![255u8; (W * H * 4) as usize];
    draw_chevron(&mut right, W, 12, 12, span, 1.0, ink, true);

    // Vertex end has one ink row, open end has two. Previous (left) points at x=7; Next (right)
    // points at x=17 (point_end = 12 - span/2, open_end = 12 + span/2).
    let point_end = 12 - span / 2;
    let open_end = 12 + span / 2;
    for (buffer, point, open, name) in [
        (&left, point_end, open_end, "the back one"),
        (&right, open_end, point_end, "the on one"),
    ] {
        assert_eq!(
            drawn(buffer, point).len(),
            1,
            "{name} points at one row of its end, and not two: {:?}",
            drawn(buffer, point)
        );
        assert_eq!(
            drawn(buffer, open).len(),
            2,
            "{name} opens to two rows at the other end: {:?}",
            drawn(buffer, open)
        );
    }

    // Mirror check: `drawn(back, x) == drawn(on, 2*12 - x)` for glyph columns x 7..=17; other columns
    // are empty on both sides. A same-handed duplicate would match column-for-column instead.
    for x in 12 - span / 2..=12 + span / 2 {
        assert_eq!(
            drawn(&left, x),
            drawn(&right, 2 * 12 - x),
            "the two chevrons are each other turned about at x={x}"
        );
    }

    // Height across x 7..=17 must equal `span + 1` (11): arms part ±span/2 from the middle row, the
    // same glyph square the close cross and maximize box occupy.
    for buffer in [&left, &right] {
        let ink = |x: i32, y: i32| buffer[((y * W + x) * 4) as usize] == 0;
        let (top, bottom) = (0..H)
            .find(|y| (point_end..=open_end).any(|x| ink(x, *y)))
            .zip(
                (0..H)
                    .rev()
                    .find(|y| (point_end..=open_end).any(|x| ink(x, *y))),
            )
            .expect("a chevron that was drawn");
        assert_eq!(
            bottom - top + 1,
            span + 1,
            "a chevron is a glyph tall, whatever else it is"
        );
    }
}

/// `draw_track_step` steps are mirror images: bar at the leading edge plus triangle pointing the
/// walk direction (`forward=true`: bar right, triangle right; `forward=false`: bar left, triangle
/// left), reflected across `2 * centre - 1 - x` (`31 - x`, line between columns 15 and 16).
///
/// The mark spans exactly `centre - span/2 ..= centre + span/2 - 1` columns (9..=22 for span 14,
/// even 14-wide); mirror/edge checks catch handedness and width bugs box tests cannot see.
/// XREF: `src/text/pin_chrome/transport.rs::draw_track_step`.
#[test]
fn the_two_steps_of_a_walk_are_mirrors_of_one_another() {
    const W: i32 = 32;
    const H: i32 = 24;
    let centre = 16;
    let span = 14;
    let ink = [0u8, 0, 0];

    // Rows in column `x` where blue == 0 (full-coverage black ink; partial anti-aliased pixels excluded).
    fn drawn(buffer: &[u8], x: i32) -> Vec<i32> {
        (0..H)
            .filter(|y| buffer[((*y * W + x) * 4) as usize] == 0)
            .collect()
    }

    let mut on = vec![255u8; (W * H * 4) as usize];
    draw_track_step(&mut on, W, centre, 12, span, ink, true);
    let mut back = vec![255u8; (W * H * 4) as usize];
    draw_track_step(&mut back, W, centre, 12, span, ink, false);

    // Mirror check: `drawn(back, x) == drawn(on, 31 - x)`; out-of-range mirrors skipped, and pairs
    // where both columns are empty skipped. Same-handed output would match column-for-column; a
    // mark one column too wide fails at one end only, which this catches.
    for x in 0..W {
        let mirror = 2 * centre - 1 - x;
        if !(0..W).contains(&mirror)
            || (drawn(&back, x).is_empty() && drawn(&on, mirror).is_empty())
        {
            continue;
        }
        assert_eq!(
            drawn(&back, x),
            drawn(&on, mirror),
            "the two steps are each other turned about at x={x}"
        );
    }

    // Both marks span exactly `centre - span/2` (9) ..= `centre + span/2 - 1` (22): 14 columns inside W = 32.
    for (buffer, name) in [(&on, "the on one"), (&back, "the back one")] {
        let mut columns = (0..W).filter(|x| !drawn(buffer, *x).is_empty());
        assert_eq!(
            columns.next(),
            Some(centre - span / 2),
            "{name} begins at its own near edge"
        );
        assert_eq!(
            columns.next_back(),
            Some(centre + span / 2 - 1),
            "{name} ends at its own far one"
        );
    }
}

/// Close mark is two anti-aliased diagonal strokes; partial-coverage pixels blend bar and ink, so a
/// binary column-walk painter would draw a staircase.
/// XREF: `src/text/pin_chrome/primitives.rs::draw_cross`, `stroke_segment`.
#[test]
fn the_close_mark_carries_a_share_of_the_ink_at_its_edges() {
    let side = 24usize;
    // White bar + dark ink so partial coverage is neither colour exactly; full coverage = ink, zero = bar.
    let bar = [255u8, 255, 255];
    let ink = [56u8, 58, 66] as [u8; 3];

    let surface = DibSurface::create(side as u32, side as u32).expect("a surface");
    let filled = unsafe { std::slice::from_raw_parts_mut(surface.bits(), 4 * side * side) };
    for pixel in filled.as_chunks_mut::<4>().0 {
        pixel[0] = bar[2];
        pixel[1] = bar[1];
        pixel[2] = bar[0];
        pixel[3] = 255;
    }

    paint_glyph(
        &surface,
        CaptionButtonBox {
            kind: CaptionButton::Close,
            rect: RECT {
                left: 0,
                top: 0,
                right: side as i32,
                bottom: side as i32,
            },
        },
        false,
        ink,
        1.0,
    );

    // BGRA bytes: pixel[0] is blue; ink blue = `ink[2]`, bar blue = `bar[2]`; any other value is partial coverage.
    let painted = surface.pixels();
    let partial = painted
        .as_chunks::<4>()
        .0
        .iter()
        .filter(|pixel| pixel[0] != ink[2] && pixel[0] != bar[2])
        .count();

    assert!(
        partial > 10,
        "the close mark carries part of the ink in {partial} pixels only: the pixels its \
         diagonals cross hold the area of the stroke that is in them"
    );
}

/// Walk chevron is two anti-aliased strokes; partial-coverage pixels blend bar and ink (a binary
/// column-walk painter would staircase).
/// XREF: `src/text/pin_chrome/primitives.rs::draw_chevron`, `stroke_segment`.
#[test]
fn the_chevrons_arms_carry_a_share_of_the_ink() {
    let side = 24usize;
    // White bar + dark ink so partial coverage is neither colour exactly; full coverage = ink, zero = bar.
    let bar = [255u8, 255, 255];
    let ink = [56u8, 58, 66];

    let surface = DibSurface::create(side as u32, side as u32).expect("a surface");
    let filled = unsafe { std::slice::from_raw_parts_mut(surface.bits(), 4 * side * side) };
    for pixel in filled.as_chunks_mut::<4>().0 {
        pixel[0] = bar[2];
        pixel[1] = bar[1];
        pixel[2] = bar[0];
        pixel[3] = 255;
    }

    paint_glyph(
        &surface,
        CaptionButtonBox {
            kind: CaptionButton::Next,
            rect: RECT {
                left: 0,
                top: 0,
                right: side as i32,
                bottom: side as i32,
            },
        },
        false,
        ink,
        1.0,
    );

    // BGRA bytes: pixel[0] is blue; ink blue = `ink[2]`, bar blue = `bar[2]`; any other value is partial coverage.
    let painted = surface.pixels();
    let partial = painted
        .as_chunks::<4>()
        .0
        .iter()
        .filter(|pixel| pixel[0] != ink[2] && pixel[0] != bar[2])
        .count();

    assert!(
        partial > 10,
        "the walk buttons' chevron carries part of the ink in {partial} pixels only: the pixels \
         its arms cross hold the area of the stroke that is in them"
    );
}

/// State buttons (`AlwaysOnTop` on, `Detach` on a detached window) use `palette.number` ink with a
/// persistent `palette.hover(0.10)` wash; hovered offered `AlwaysOnTop` uses `palette.lit(number)` +
/// `hover(0.15)`. `AlwaysOnTop` off draws `palette.faded()`; a detached `Detach` ignores hover; an
/// offered hovered `Detach` draws `palette.foreground` + `hover(0.10)`.
/// XREF: `src/text/pin_chrome/caption.rs::paint_button`, `src/text/pin_chrome/primitives.rs::ChromePalette`.
#[test]
fn a_window_s_own_states_are_said_in_the_ink_they_are_read_in() {
    let palette = ChromePalette {
        background: [40, 44, 52],
        foreground: [171, 178, 191],
        accent: [97, 175, 239],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };
    // 9 * 46 = 414 px at 96 dpi: all 9 kinds fit (`maximizable=true`, `full_mode_offered=false`).
    let (width, height) = (9 * 46, 30);
    let surface = DibSurface::create(width as u32, height as u32).expect("a surface");

    let strip = |detachable: bool,
                 always_on_top: bool,
                 hovered: Option<CaptionButton>,
                 pressed: Option<CaptionButton>| {
        let caption = Caption {
            title: "picture.png",
            detail: "",
            read_only: false,
            maximized: false,
            maximizable: true,
            detachable,
            always_on_top,
            full_mode: None,
            hovered,
            pressed,
            loading: None,
        };
        paint_caption(&surface, &palette, &caption, 96);
        surface.pixels().to_vec()
    };

    let box_of = |kind: CaptionButton| {
        button_boxes(width, height, 96, true, false)
            .into_iter()
            .find(|button| button.kind == kind)
            .expect("a caption this wide carries every button")
    };

    // Unique RGB triples in one button box: surface bytes are BGRA, so swap `index+2,+1,+0`.
    fn inks(button: &CaptionButtonBox, width: i32, painted: &[u8]) -> Vec<[u8; 3]> {
        let mut seen: Vec<[u8; 3]> = Vec::new();
        for y in button.rect.top..button.rect.bottom {
            for x in button.rect.left..button.rect.right {
                let index = (y as usize * width as usize + x as usize) * 4;
                let pixel = [painted[index + 2], painted[index + 1], painted[index]];
                if !seen.contains(&pixel) {
                    seen.push(pixel);
                }
            }
        }
        seen
    }

    let pin = box_of(CaptionButton::AlwaysOnTop);
    let detach = box_of(CaptionButton::Detach);

    // AlwaysOnTop on: number ink + hover(0.10) wash, no foreground.
    let kept = inks(&pin, width, &strip(true, true, None, None));
    assert!(
        kept.contains(&palette.number),
        "a pin kept on top is drawn in the ink that state is read in: {kept:?}"
    );
    assert!(
        kept.contains(&palette.hover(0.10)),
        "and stands in the wash of a button that is saying something"
    );
    assert!(
        !kept.contains(&palette.foreground),
        "with nothing of a bare button left on it: {:?}",
        palette.foreground
    );

    let held = inks(
        &pin,
        width,
        &strip(true, true, Some(CaptionButton::AlwaysOnTop), None),
    );
    assert!(
        held.contains(&palette.lit(palette.number)),
        "and under the hand the same ink a step further toward white: {held:?}"
    );
    assert!(
        held.contains(&palette.hover(0.15)),
        "washed the way a hovered button of the strip is"
    );

    // AlwaysOnTop off at rest: faded ink, no number ink.
    let free = inks(&pin, width, &strip(true, false, None, None));
    assert!(
        free.contains(&palette.faded()),
        "a pin that is not kept on top is drawn in the faded ink: {free:?}"
    );
    assert!(!free.contains(&palette.number));

    // Detached window's `Detach` (`detachable=false`): number ink + hover(0.10) wash; unchanged by hover.
    let own = inks(&detach, width, &strip(false, false, None, None));
    assert!(
        own.contains(&palette.number),
        "a window's own detach wears the ink its state is read in: {own:?}"
    );
    assert!(
        own.contains(&palette.hover(0.10)),
        "and stands in the wash the pin beside it stands in"
    );
    assert_eq!(
        own,
        inks(
            &detach,
            width,
            &strip(false, false, Some(CaptionButton::Detach), None)
        ),
        "a pointer on a detach the window does not offer is a pointer on nothing"
    );
    for absent in [palette.faded(), palette.foreground] {
        assert!(
            !own.contains(&absent),
            "with nothing of a spent road left on it: {absent:?}"
        );
    }

    // Offered `Detach` (`detachable=true`) hovered: foreground ink + hover(0.10) wash, never number.
    let live = inks(
        &detach,
        width,
        &strip(true, false, Some(CaptionButton::Detach), None),
    );
    assert!(
        live.contains(&palette.foreground),
        "a detach a pin still has is drawn in the caption's own ink"
    );
    assert!(
        live.contains(&palette.hover(0.10)),
        "and is washed by the pointer, the way its neighbours are"
    );
    assert!(!live.contains(&palette.number));
}

/// Caption width order: title ellipsized while room allows, pill dropped, title dropped
/// (`title_fits` false), then buttons dropped left-to-right; `caption_fits` stays true for any
/// `width > 0` (bare bar). This test pins `title_room` arithmetic and that `title_fits` falls before
/// `caption_fits` ever does.
/// XREF: `src/text/pin_chrome/caption.rs::title_room`, `title_fits`, `caption_fits`.
#[test]
fn a_caption_gives_up_its_name_before_it_gives_up_itself() {
    // At 96 dpi: 46 px/button (`BUTTON_PIXELS`), never shrunk; `capacity = width / 46`, suffix packed
    // from the right; `title_room` = width - kept*46 - 2 * TITLE_PADDING_PIXELS (24 px = 12 px each end).
    assert_eq!(
        title_room(600, 96, true, false),
        600 - 9 * 46 - 24,
        "a caption wide enough carries the walk as well"
    );
    assert_eq!(
        title_room(240, 96, true, false),
        240 - 5 * 46 - 24,
        "and a narrower one carries only the five buttons that fit"
    );

    // Thresholds: 600 px title fits; 240/210 px `title_fits` false but `caption_fits` true; 20 px bare bar fits.
    assert!(
        title_fits(600, 96, true, false) && caption_fits(600, 96, true),
        "a wide caption says the name of what is pinned"
    );
    assert!(
        !title_fits(240, 96, true, false) && caption_fits(240, 96, true),
        "a narrow one gives the name up and keeps the strip: it still carries five buttons, which is not a name's worth of room"
    );
    assert!(
        !title_fits(210, 96, true, false) && caption_fits(210, 96, true),
        "and one narrower still keeps its caption: four buttons and no name is a command bar, not a strip to give up"
    );
    assert!(
        caption_fits(20, 96, true),
        "and a caption too narrow for even close is a bare bar rather than no bar at all"
    );

    // Non-maximizable drops `Maximize` (8 kinds) -> +46 px title room: at 460 px `title_fits` is true
    // with `maximizable=false`, false with true.
    assert!(
        !title_fits(460, 96, true, false) && title_fits(460, 96, false, false),
        "a caption's room is measured against the buttons it is actually carrying"
    );

    // Scale: at 192 dpi (200%) 480 px = 2 x 240 px still fails `title_fits`; `caption_fits` true at both.
    assert!(!title_fits(240, 96, true, false) && !title_fits(480, 192, true, false));
    assert!(caption_fits(240, 96, true) && caption_fits(480, 192, true));
}

/// Read-only pill: a page caption (`read_only=true`) paints the pill just left of `title_right`
/// (`title_right - scaled(READ_ONLY_PILL_GAP_PIXELS)`, vertically centred); a non-page caption leaves
/// the pill box as background in this fixture. Tested at 96 and 144 dpi (100%/150%).
/// XREF: `src/text/pin_chrome/caption.rs::Caption::read_only`,
/// `src/text/pin_chrome/page_marks.rs::paint_read_only_pill`, `read_only_pill_box`.
#[test]
fn a_page_says_it_is_read_only_and_a_caption_for_another_kind_does_not() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };

    for dpi in [96u32, 144] {
        let scale = dpi as f32 / 96.0;
        let width = (600.0 * scale) as u32;
        let height = (30.0 * scale) as u32;
        let surface = DibSurface::create(width, height).expect("a surface");
        let strip = |read_only: bool| {
            let caption = Caption {
                detachable: true,
                title: "notes.txt",
                detail: "",
                read_only,
                maximized: false,
                maximizable: true,
                always_on_top: true,
                full_mode: None,
                hovered: None,
                pressed: None,
                loading: None,
            };
            paint_caption(&surface, &palette, &caption, dpi);
            surface.pixels()
        };
        let page = strip(true);
        let picture = strip(false);

        let buttons = button_boxes(width as i32, height as i32, dpi, true, false);
        let title_right = buttons
            .iter()
            .map(|button| button.rect.left)
            .min()
            .unwrap_or(width as i32);
        let pill =
            page_marks::read_only_pill_box(&surface, width as i32, height as i32, title_right, dpi);
        assert!(
            pill.right - pill.left > 0,
            "a caption {width} wide has room for the pill at {dpi} dpi"
        );

        let background = palette.background;
        let ink_at = |pixels: &[u8], x: i32, y: i32| {
            let at = (y as usize * width as usize + x as usize) * 4;
            pixels[at..at + 3] != background
        };
        let said = |pixels: &[u8]| {
            (pill.left..pill.right)
                .flat_map(|x| (pill.top..pill.bottom).map(move |y| (x, y)))
                .any(|(x, y)| ink_at(pixels, x, y))
        };

        assert!(
            said(&page),
            "a page's caption says it is read only in the pill's own box, at {dpi} dpi"
        );
        assert!(
            !said(&picture),
            "and a caption that is not a page's says nothing there, at {dpi} dpi"
        );
    }
}

/// Title room stops at the pill's left edge (`name_right = pill.left`), not at the buttons: a long
/// title's pixels never enter the pill box, and where `title_fits` holds but `title_fits_beside_pill`
/// fails the name is still drawn and the pill is dropped.
/// XREF: `src/text/pin_chrome/caption.rs::title_fits`, `title_fits_beside_pill`.
#[test]
fn a_name_stops_at_the_pill_and_is_only_given_up_where_the_pill_takes_its_room() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };

    let strip = |width: u32, title: &str, read_only: bool| {
        let surface = DibSurface::create(width, 30).expect("a surface");
        let caption = Caption {
            detachable: true,
            title,
            detail: "",
            read_only,
            maximized: false,
            maximizable: true,
            always_on_top: true,
            full_mode: None,
            hovered: None,
            pressed: None,
            loading: None,
        };
        paint_caption(&surface, &palette, &caption, 96);
        surface.pixels()
    };

    // 600 px: room for title + pill; the long title is cut at the pill's left edge.
    let width = 600u32;
    let surface = DibSurface::create(width, 30).expect("a surface");
    let buttons = button_boxes(width as i32, 30, 96, true, false);
    let title_right = buttons
        .iter()
        .map(|button| button.rect.left)
        .min()
        .unwrap_or(width as i32);
    let pill = page_marks::read_only_pill_box(&surface, width as i32, 30, title_right, 96);

    // Strip with empty title vs long title (both `read_only=true`): only the title pixels differ.
    let pill_only = strip(width, "", true);
    let named = strip(
        width,
        "a rather long file name that has to be cut short.txt",
        true,
    );
    let background = palette.background;
    for y in 0..30i32 {
        for x in 0..width as i32 {
            let at = (y as usize * width as usize + x as usize) * 4;
            if named[at..at + 3] != pill_only[at..at + 3] {
                assert!(
                    x < pill.left,
                    "the name reached into the pill's own room at {x},{y}: the name's room is the \
                     pill's left edge, not the buttons'"
                );
            }
        }
    }

    // `narrow` = first width where `title_fits` && !`title_fits_beside_pill`: name kept, pill dropped;
    // strip with `read_only=false` still paints ink for "notes.txt".
    let narrow = (160..width as i32)
        .find(|width| {
            title_fits(*width, 96, true, false) && !title_fits_beside_pill(*width, 96, true, false)
        })
        .expect("a caption width where the pill's own room is the difference");
    let narrow = narrow as u32;
    let without_pill = strip(narrow, "notes.txt", false);
    let said = (0..narrow as i32).any(|x| {
        (0..30i32).any(|y| {
            let at = (y as usize * narrow as usize + x as usize) * 4;
            without_pill[at..at + 3] != background
        })
    });
    assert!(
        said,
        "a caption with no pill and no room for one still says the file's name: it is not the \
         pill's room it is giving up"
    );
}

/// Pill right cap survives the label run: `RunPainter::draw` fills its rect background over the whole
/// box, so `paint_read_only_pill` stops the label rect at `box_.right - padding`; the rightmost
/// pixel of the middle row (`box_.right - 1`) must stay closer to `palette.accent` (ring, 0.55
/// coverage over wash) than to `wash = blend(background, accent, 0.14)`.
/// XREF: `src/text/pin_chrome/page_marks.rs::paint_read_only_pill`.
#[test]
fn the_pills_ring_closes_at_the_end_the_words_stop_at() {
    let palette = ChromePalette {
        background: [30, 32, 40],
        foreground: [220, 220, 220],
        accent: [80, 170, 240],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: true,
    };

    for dpi in [96u32, 144] {
        let scale = dpi as f32 / 96.0;
        let (width, height) = ((600.0 * scale) as u32, (30.0 * scale) as u32);
        let surface = DibSurface::create(width, height).expect("a surface");
        let buttons = button_boxes(width as i32, height as i32, dpi, true, false);
        let title_right = buttons
            .iter()
            .map(|button| button.rect.left)
            .min()
            .unwrap_or(width as i32);
        let box_ =
            page_marks::read_only_pill_box(&surface, width as i32, height as i32, title_right, dpi);
        page_marks::paint_read_only_pill(&surface, &palette, box_, dpi);

        let middle = (box_.top + box_.bottom) / 2;
        // Surface is BGRA (blue at index 0); `at` returns RGB.
        let at = |x: i32, y: i32| {
            let index = (y as usize * width as usize + x as usize) * 4;
            let pixels = surface.pixels();
            [pixels[index + 2], pixels[index + 1], pixels[index]]
        };
        let wash = text_paint::blend(palette.background, palette.accent, 0.14);
        let distance = |colour: [u8; 3], from: [u8; 3]| {
            let mut total = 0i32;
            for channel in 0..3 {
                let gap = colour[channel] as i32 - from[channel] as i32;
                total += gap * gap;
            }
            total
        };

        let edge = at(box_.right - 1, middle);
        assert!(
            distance(edge, palette.accent) < distance(edge, wash),
            "the pill's rightmost pixel at {dpi} dpi is the ring rather than the wash a run's \
             background leaves: it was {edge:?}"
        );
    }
}

/// Facts run after `TITLE_DETAIL_SEPARATOR` in `palette.number` ink when the whole title fits;
/// detail is cut with `…` when remaining room is short, and omitted (`detail_complete=false`, no
/// separator) when the title is cut or no detail fits. Title pixels are unchanged by facts; changing
/// numbers ink alters pixels only past the title's right edge.
/// XREF: `src/text/pin_chrome/caption.rs::caption_text_layout`, `caption_text_layout_with`.
#[test]
fn the_details_follow_the_whole_name_after_a_separator_and_are_cut_with_an_ellipsis() {
    let palette = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [209, 154, 102],
        value: [209, 154, 102],
        dark: false,
    };
    let green_ink = ChromePalette {
        background: [250, 250, 250],
        foreground: [30, 30, 30],
        accent: [10, 90, 200],
        blue: [97, 175, 239],
        caption: [97, 175, 239],
        number: [40, 160, 90],
        value: [40, 160, 90],
        dark: false,
    };
    let caption_with = |width: u32, title: &'static str, detail: &'static str| {
        let surface = DibSurface::create(width, 30).expect("a surface");
        let caption = Caption {
            title,
            detail,
            maximized: false,
            read_only: false,
            maximizable: true,
            detachable: true,
            always_on_top: true,
            full_mode: None,
            hovered: None,
            pressed: None,
            loading: None,
        };
        (surface, caption)
    };

    let detail = "Video · 1.4 GB · 1:42:07 · 1920 × 1080";
    let width = 760u32;
    let (surface, plain) = caption_with(width, "clip.mp4", "");
    paint_caption(&surface, &palette, &plain, 96);
    let title_only = surface.pixels().to_vec();

    let (surface, rich) = caption_with(width, "clip.mp4", detail);
    paint_caption(&surface, &palette, &rich, 96);
    let with_detail = surface.pixels().to_vec();
    assert_ne!(
        with_detail, title_only,
        "a caption with details painted the strip that had none"
    );

    // 760 px layout: title whole, separator then detail whole (`detail_complete == true`).
    let layout = caption_text_layout(
        width as i32,
        30,
        96,
        true,
        false,
        false,
        false,
        "clip.mp4",
        detail,
    );
    let title = layout
        .title
        .as_ref()
        .expect("the name fits beside the facts");
    let separator = layout
        .separator
        .as_ref()
        .expect("a separator follows the name");
    let detail_run = layout
        .detail
        .as_ref()
        .expect("the facts follow the separator");
    assert!(layout.detail_complete);
    assert!(separator.left >= title.left + title.width);
    assert!(detail_run.left >= separator.left + separator.width);
    assert_eq!(detail_run.text, detail);

    let name_end = title.left + title.width;
    for y in 0..30usize {
        for x in 0..(name_end as usize) {
            let index = (y * width as usize + x) * 4;
            assert_eq!(
                with_detail[index..index + 4],
                title_only[index..index + 4],
                "the name's own pixels moved at ({x}, {y}) once facts followed it"
            );
        }
    }

    // Green numbers ink changes the strip past `name_end`; name pixels stay identical to the base.
    let (surface, green) = caption_with(width, "clip.mp4", detail);
    paint_caption(&surface, &green_ink, &green, 96);
    let green_detail = surface.pixels().to_vec();
    assert_ne!(
        green_detail, with_detail,
        "the facts ignored the palette's numbers colour"
    );
    for y in 0..30usize {
        for x in 0..(name_end as usize) {
            let index = (y * width as usize + x) * 4;
            assert_eq!(
                green_detail[index..index + 4],
                with_detail[index..index + 4],
                "the numbers colour reached the name at ({x}, {y})"
            );
        }
    }

    // 530 px: title whole, separator drawn, detail cut ending in `…`, `detail_complete == false`.
    let narrow = 530u32;
    let (surface, plain) = caption_with(narrow, "clip.mp4", "");
    paint_caption(&surface, &palette, &plain, 96);
    let narrow_plain = surface.pixels().to_vec();
    let (surface, rich) = caption_with(narrow, "clip.mp4", detail);
    paint_caption(&surface, &palette, &rich, 96);
    assert_ne!(
        surface.pixels(),
        narrow_plain.as_slice(),
        "a narrow caption with details painted nothing after the name"
    );
    let narrow_layout = caption_text_layout(
        narrow as i32,
        30,
        96,
        true,
        false,
        false,
        false,
        "clip.mp4",
        detail,
    );
    assert!(narrow_layout.separator.is_some());
    let cut = narrow_layout
        .detail
        .as_ref()
        .expect("a cut run of facts is still drawn");
    assert!(
        cut.text.ends_with('\u{2026}'),
        "the cut run ends in an ellipsis: {}",
        cut.text
    );
    assert!(!narrow_layout.detail_complete);
}

/// No facts -> no separator/detail (`detail_complete=true`). A title too long for the strip is cut
/// with `…` and facts are omitted (`detail_complete=false`); `part_at` hits it as `Filename`, and
/// `caption_tooltip_text` gives `Filename` the full line (`title · detail`), `Detail` its own text.
#[test]
fn a_caption_without_facts_has_no_separator_and_a_long_name_leaves_the_facts_for_its_tooltip() {
    let plain = caption_text_layout(760, 30, 96, true, false, false, false, "photo.png", "");
    assert!(plain.separator.is_none());
    assert!(plain.detail.is_none());
    assert!(plain.detail_complete);

    let long = caption_text_layout(
        540,
        30,
        96,
        true,
        false,
        false,
        false,
        "a rather long file name that has to be cut short.txt",
        "Image · 12.4 MB · 4032 × 3024",
    );
    assert!(long.separator.is_none());
    assert!(long.detail.is_none());
    assert!(!long.detail_complete);
    let title = long.title.as_ref().expect("the cut name is still drawn");
    assert!(title.text.ends_with('\u{2026}'));
    assert_eq!(
        long.part_at(title.left + 1, 15),
        Some(CaptionTextPart::Filename),
        "the pointer is on the file's name, which is what carries the facts tooltip"
    );
    assert_eq!(
        caption_tooltip_text(
            CaptionTextPart::Filename,
            "a rather long file name that has to be cut short.txt",
            "Image · 12.4 MB · 4032 × 3024"
        ),
        "a rather long file name that has to be cut short.txt · Image · 12.4 MB · 4032 × 3024",
        "the name's tooltip says the whole line, not the facts alone"
    );
    assert_eq!(
        caption_tooltip_text(
            CaptionTextPart::Detail,
            "a rather long file name that has to be cut short.txt",
            "Image · 12.4 MB · 4032 × 3024"
        ),
        "Image · 12.4 MB · 4032 × 3024",
        "the facts' tooltip says their own wording"
    );
    assert_eq!(
        caption_tooltip_text(CaptionTextPart::Filename, "photo.png", ""),
        "photo.png",
        "a caption with no facts still names its file"
    );
}

/// Caption narrowed past its name (`width=300`, `buttons_fit=false`): no title/detail runs, but
/// `line_present=true` and `name_right=24` (leftmost kept button's left); `part_at` returns `None`
/// over the empty room while `tooltip_part_at` returns `Filename` for `0..name_right` x `0..height`;
/// `run_anchor(Filename)` is `0..name_right` x `0..height`.
/// GOTCHA: `part_at` `None` keeps the right-click copy menu off the empty room
/// (`src/ui/preview_window/pin_input.rs::pinned_caption_text_at`, `src/ui/preview_window/window_proc.rs`).
#[test]
fn a_caption_narrowed_past_its_name_owes_its_line_to_the_empty_title_room() {
    let layout = caption_text_layout(
        300,
        30,
        96,
        true,
        false,
        false,
        false,
        "photo.png",
        "Image · 12.4 MB · 4032 × 3024",
    );
    assert!(layout.title.is_none(), "no name fits at this width");
    assert!(layout.detail.is_none(), "no facts fit either");
    assert!(
        layout.name_right > 0,
        "the room left of the buttons is real"
    );
    assert_eq!(
        layout.part_at(1, 15),
        None,
        "no run is drawn to right-click"
    );
    assert_eq!(
        layout.tooltip_part_at(1, 15),
        Some(CaptionTextPart::Filename),
        "the empty room at the strip's top left still owes the captioned line"
    );
    assert_eq!(
        layout.tooltip_part_at(layout.name_right, 15),
        None,
        "the button strip is not the empty title room"
    );
    assert_eq!(
        layout.tooltip_part_at(1, 30),
        None,
        "the room answers only the caption's own rows"
    );
    let anchor = layout
        .run_anchor(CaptionTextPart::Filename)
        .expect("the empty title room anchors the tooltip");
    assert_eq!(anchor.left, 0);
    assert_eq!(anchor.right, layout.name_right);
    assert_eq!(anchor.top, 0);
    assert_eq!(anchor.bottom, 30);
}
