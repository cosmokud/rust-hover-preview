use super::*;

/// `sort_key_of` maps the four property keys whose column order the pin's previous/next can reproduce (`src/shell/explorer_hook/view_sort.rs::SortKey`: `PKEY_ITEM_NAME_DISPLAY`, `PKEY_DATE_MODIFIED`, `PKEY_SIZE`, and `PKEY_FILE_TYPE`) to their `SortKey`; all four are `FMTID_Storage` System keys matching Windows' own `PKEY_*` definitions (`PKEY_FILE_TYPE` is `PKEY_ItemTypeText`, pid 4, Explorer's `Type` sort column — see the `view_sort.rs` GOTCHA); keys are compared whole, never by localized column names.
/// CONTRACT: any other `PROPERTYKEY` -> `None` (e.g. `Date created`, same fmtid pid 15); `src/shell/explorer_hook/view_sort.rs::note_view_sort` then removes the folder's remembered sort (`VIEW_SORT`) and `src/ui/preview_window/pin_navigation.rs` walks in name order.
#[test]
fn a_sort_column_is_told_apart_by_the_property_it_is_on() {
    for (key, expected) in [
        (PKEY_ITEM_NAME_DISPLAY, SortKey::Name),
        (PKEY_DATE_MODIFIED, SortKey::DateModified),
        (PKEY_SIZE, SortKey::Size),
        (PKEY_FILE_TYPE, SortKey::FileType),
    ] {
        assert_eq!(sort_key_of(&key), Some(expected));
    }

    // An unmapped column -> None: `note_view_sort` removes the folder's remembered sort, and the
    // pin walk falls back to name order rather than half-reproducing a sort it has no comparison for.
    assert_eq!(
        sort_key_of(&PROPERTYKEY {
            fmtid: GUID::from_u128(0xb725f130_47ef_101a_a5f1_02608c9eebac),
            pid: 15,
        }),
        None,
        "`Date created` is a column this app has no comparison for"
    );
}

/// `sort_from_columns(count, flags, column)` -> `None` when `count <= 0`: a view with no sort columns is a normal answer (nothing to reproduce).
/// CONTRACT: also `None` when auto-arrange is off (`FWF_AUTOARRANGE` clear: items where dropped), when no column was read, or when `sort_key_of` rejects the key; `src/shell/explorer_hook/view_sort.rs::note_view_sort` removes the folder's remembered sort, and the pin walk falls back to name order.
#[test]
fn a_view_with_no_sort_columns_is_no_sort() {
    assert_eq!(
        sort_from_columns(
            0,
            FWF_AUTOARRANGE.0 as u32,
            Some((PKEY_ITEM_NAME_DISPLAY, SORT_ASCENDING))
        ),
        None,
        "no columns is a view whose order there is nothing to reproduce"
    );
}

/// `is_search_ms_url` accepts a `search-ms:` URL (`trim_start` then ASCII-case-insensitive prefix `search-ms:`), and `src/shell/explorer_hook/view_sort.rs::view_folder_path` returns `None` for one: a search view is relevance-ordered across folders, has no folder to key a sort against, and nothing is remembered for it.
/// XREF: `src/shell/explorer_hook/locations.rs::is_search_ms_url`, `src/shell/explorer_hook/view_sort.rs::view_folder_path`, `note_view_sort`.
#[test]
fn a_search_view_has_no_folder_to_remember_a_sort_against() {
    assert!(
        is_search_ms_url("search-ms:query=x&crumb=location:C:\\art"),
        "which is what a search view's own URL looks like"
    );
    assert!(
        !is_search_ms_url("file:///C:/art"),
        "and an ordinary folder is not one"
    );
}

/// `sort_from_columns` carries direction in `ViewSort.descending` (`direction == SORT_DESCENDING`); key and direction together are the walk (`src/ui/preview_window/pin_navigation.rs` reverses the key comparison for descending while keeping the name tie-break ascending).
/// XREF: `src/shell/explorer_hook/view_sort.rs::sort_from_columns`, `ViewSort`.
#[test]
fn a_sort_says_which_way_it_runs() {
    let ascending = sort_from_columns(
        1,
        FWF_AUTOARRANGE.0 as u32,
        Some((PKEY_SIZE, SORT_ASCENDING)),
    );
    let descending = sort_from_columns(
        1,
        FWF_AUTOARRANGE.0 as u32,
        Some((PKEY_SIZE, SORT_DESCENDING)),
    );

    assert_eq!(
        ascending,
        Some(ViewSort {
            key: SortKey::Size,
            descending: false
        })
    );
    assert_eq!(
        descending,
        Some(ViewSort {
            key: SortKey::Size,
            descending: true
        })
    );
}

/// `hover_location_changed(previous, current)` compares each of `HoverLocation`'s four facts (`folder`, `search_root`, `location_url`, `view_hwnd`) only where both looks answered it (`Some` on both sides); `None` on either side never reads as a change.
/// WHY: the folder is a shell-object walk to a filesystem path and can fail on a share, slow disk, or library while another look succeeds. Read as one "first fact that answered" key, the same place flipped between `folder:-` and `url:-` and each look read as a change, taking the preview down and putting it back (the blink).
/// `HoverLocation::was_answered` is false only when all four facts are `None` (no place to compare against); when both looks answered a fact and differ (another folder, search root, URL, or view handle), `hover_location_changed` is `true`.
/// XREF: `src/shell/explorer_hook/hover_location.rs::hover_location_changed`, `HoverLocation::was_answered`.
#[test]
fn a_place_is_told_apart_by_the_facts_both_looks_answered() {
    let view = |folder: Option<&str>, url: Option<&str>, hwnd: isize| HoverLocation {
        folder: folder.map(str::to_string),
        search_root: None,
        location_url: url.map(str::to_string),
        view_hwnd: Some(hwnd),
    };
    let here = view(Some("D:\\Pictures"), Some("file:///D:/Pictures"), 0x1234);

    assert!(
        !hover_location_changed(&here, &view(None, Some("file:///D:/Pictures"), 0x1234)),
        "a folder the shell could not walk out this time is the same place"
    );
    assert!(
        !hover_location_changed(&view(None, Some("file:///D:/Pictures"), 0x1234), &here),
        "and so is reading it again on the next look"
    );
    assert!(
        hover_location_changed(
            &here,
            &view(Some("D:\\Videos"), Some("file:///D:/Pictures"), 0x1234)
        ),
        "another folder is another place"
    );
    assert!(
        hover_location_changed(
            &here,
            &view(Some("D:\\Pictures"), Some("file:///D:/Videos"), 0x1234)
        ),
        "and so is the same window arrived at another URL"
    );
    assert!(
        hover_location_changed(
            &here,
            &view(Some("D:\\Pictures"), Some("file:///D:/Pictures"), 0x5678)
        ),
        "and so is another view of it, in a window of its own"
    );

    let nothing = HoverLocation::default();
    assert!(
        !nothing.was_answered(),
        "a look that answered nothing is not a place to compare against"
    );
    assert!(here.was_answered(), "a look that answered one is");
}

/// `drawn_name_width(name, dpi)` measures the drawn width of `name` (`GetTextExtentPoint32W` with the shell's icon-title font at `NAME_FONT_SCALE`): a longer name measures wider (test: short < middle < long, all > 0), which lets `HoveredItem::name_box` narrow the view's reported column to the name's own width.
/// XREF: `src/shell/explorer_hook/views.rs::drawn_name_width`, `HoveredItem::name_box`, `NAME_FONT_SCALE`.
#[test]
fn a_name_is_measured_by_what_it_takes() {
    let short = drawn_name_width("aa.txt", 96).expect("a short name measures");
    let middle = drawn_name_width("mid-length-name.txt", 96).expect("a middle name measures");
    let long =
        drawn_name_width("a-very-long-file-name-here.txt", 96).expect("a long name measures");

    assert!(short > 0, "a name takes some room: {short}");
    assert!(
        short < middle && middle < long,
        "a longer name takes more room: {short} < {middle} < {long}"
    );
}

/// `drawn_name_width(name, dpi)` scales the shell icon-title font (`SPI_GETICONTITLELOGFONT`, written for the system DPI) by `dpi / GetDpiForSystem()`, so the same name at `dpi` 192 measures about twice its width at 96 (ratio within 0.05).
/// WHY: the item provider often reports no window, so `region_display_dpi` derives the display from the middle of the item's text box; measuring at the system scale on a 200% display gave half the name's width and covered it.
/// XREF: `src/shell/explorer_hook/views.rs::drawn_name_width`, `region_display_dpi`, `NAME_FONT_SCALE`.
#[test]
fn a_name_is_measured_at_the_scale_of_its_display() {
    let plain = drawn_name_width("mid-length-name.txt", 96).expect("a name measures");
    let scaled = drawn_name_width("mid-length-name.txt", 192).expect("a name measures");

    let ratio = scaled as f32 / plain as f32;
    assert!(
        (ratio - 2.0).abs() < 0.05,
        "twice the display draws twice the name: {plain} vs {scaled}"
    );
}

/// `drawn_name_width(name, 0)` -> `None` (`dpi == 0` = no known display): `HoveredItem::name_box` leaves the box as the view reported it rather than measuring at another display's scale.
/// XREF: `src/shell/explorer_hook/views.rs::drawn_name_width`, `HoveredItem::name_box`.
#[test]
fn a_name_without_a_display_is_not_measured() {
    assert_eq!(drawn_name_width("report.txt", 0), None);
}

/// `drawn_name_width("", dpi)` -> `None`: an empty name has no width to keep a preview off, so `HoveredItem::name_box` keeps the box the view reported.
/// XREF: `src/shell/explorer_hook/views.rs::drawn_name_width`, `HoveredItem::name_box`.
#[test]
fn a_name_with_nothing_in_it_is_not_measured() {
    assert_eq!(drawn_name_width("", 96), None);
}

/// The measured name is cell 0 as shown, extension included: `drawn_name_width("report.txt")` is wider than `drawn_name_width("report")`; a preview is kept off the whole drawn name, not its stem.
#[test]
fn a_name_is_measured_with_its_extension() {
    let listed = drawn_name_width("report.txt", 96).expect("a listed name measures");
    let stem = drawn_name_width("report", 96).expect("a stem measures");

    assert!(
        listed > stem,
        "the extension takes room of its own: {stem} vs {listed}"
    );
}

/// `text_boxes` on a `Details` row's four side-by-side text pieces: `name` is the leftmost piece (1160..1396, the `Name` column), `all` is the union through the last column (right edge 1740), and `columns` is `all.right > name.right` -> true (the item is a row of its view, not a box).
/// XREF: `src/shell/explorer_hook/ui_elements.rs::text_boxes`, `src/shell/explorer_hook/views.rs::ItemText`.
#[test]
fn a_details_rows_text_is_read_as_a_row() {
    let text = text_boxes(&[
        RECT {
            left: 1160,
            top: 372,
            right: 1396,
            bottom: 391,
        },
        RECT {
            left: 1396,
            top: 372,
            right: 1540,
            bottom: 391,
        },
        RECT {
            left: 1540,
            top: 372,
            right: 1660,
            bottom: 391,
        },
        RECT {
            left: 1660,
            top: 372,
            right: 1740,
            bottom: 391,
        },
    ])
    .expect("a row that draws text");

    assert_eq!(text.name.left, 1160, "the name is the leftmost piece");
    assert_eq!(text.name.right, 1396, "which is the `Name` column");
    assert_eq!(
        text.all.right, 1740,
        "the row's text stops at its last column"
    );
    assert!(text.columns, "the columns beside the name make it a row");
}

/// A `Content` row reads the same way although its name is drawn at `NAME_FONT_SCALE` (125% of the icon font) and its columns sit on different lines: `name` is still the leftmost piece (left 1204), `all.right` is the last column's edge (1889), and `columns` is true.
/// XREF: `src/shell/explorer_hook/ui_elements.rs::text_boxes`, `src/shell/explorer_hook/views.rs::NAME_FONT_SCALE`.
#[test]
fn a_content_rows_text_is_read_as_a_row() {
    let text = text_boxes(&[
        RECT {
            left: 1204,
            top: 349,
            right: 1504,
            bottom: 371,
        },
        RECT {
            left: 1542,
            top: 354,
            right: 1600,
            bottom: 370,
        },
        RECT {
            left: 1578,
            top: 371,
            right: 1617,
            bottom: 387,
        },
        RECT {
            left: 1836,
            top: 371,
            right: 1889,
            bottom: 387,
        },
    ])
    .expect("a row that draws text");

    assert_eq!(text.name.left, 1204, "the name is the leftmost piece");
    assert_eq!(
        text.all.right, 1889,
        "the row's text stops at its last column"
    );
    assert!(text.columns, "the details beside the name make it a row");
}

/// Text drawn under the name is not beside it: `text_boxes` sets `columns = all.right > name.right`, so a single label under an icon (`all == name`) and stacked tile lines (same left/right; `name` is the topmost line, 346..362) both answer `columns = false`; such items are placed by their box.
/// XREF: `src/shell/explorer_hook/ui_elements.rs::text_boxes`, `src/shell/explorer_hook/views.rs::ItemText::columns`.
#[test]
fn text_under_the_name_is_not_a_column_beside_it() {
    let label = text_boxes(&[RECT {
        left: 1235,
        top: 602,
        right: 1312,
        bottom: 618,
    }])
    .expect("a label that draws text");
    assert_eq!(label.all, label.name, "the label is all of the text");
    assert!(
        !label.columns,
        "a label under an icon has nothing beside it"
    );

    let stacked = text_boxes(&[
        RECT {
            left: 1193,
            top: 346,
            right: 1384,
            bottom: 362,
        },
        RECT {
            left: 1193,
            top: 362,
            right: 1384,
            bottom: 378,
        },
        RECT {
            left: 1193,
            top: 378,
            right: 1384,
            bottom: 394,
        },
    ])
    .expect("a tile that draws text");
    assert_eq!(stacked.name.bottom, 362, "the name is the first line");
    assert!(!stacked.columns, "the lines under it are not beside it");
}

/// `text_boxes(&[])` -> `None` (`all?` with no pieces): an item that draws no text has no `ItemText`, so `item_text_box` returns `None` and the item is measured by its box (`HoveredItem::avoid_box`).
/// XREF: `src/shell/explorer_hook/ui_elements.rs::text_boxes`, `item_text_box`; `src/shell/explorer_hook/views.rs::HoveredItem::avoid_box`.
#[test]
fn an_item_that_draws_no_text_has_no_boxes() {
    assert!(text_boxes(&[]).is_none());
}

/// `location_fact_key` normalizes one place fact so alternate Shell spellings compare equal: trim; `\\?\UNC\` -> `\\` and `\\?\` -> empty prefix; trim trailing `\`/`/` (keeping the original if trimming empties it); ASCII-lowercase, except `search-ms:` URLs whose case is kept.
/// WHY: `src/shell/explorer_hook/locations.rs::normalize_existing_path` canonicalizes a folder where it can (verbatim `\\?\...` form) and otherwise leaves the Shell spelling, so one folder answers different spellings on different looks; read raw, that spelling difference is a place change and blinks the preview.
/// CONTRACT (test): a verbatim path and a verbatim UNC share equal their plain forms; trailing separator and case fold to one key; `search-ms:query=Foo` != `search-ms:query=foo`.
/// XREF: `src/shell/explorer_hook/hover_location.rs::location_fact_key`, `HoverLocation::of`.
#[test]
fn one_place_spelled_two_ways_is_one_place() {
    assert_eq!(
        location_fact_key(r"\\?\D:\downloads"),
        location_fact_key(r"D:\downloads"),
        "the verbatim form names the path it is written around"
    );
    assert_eq!(
        location_fact_key(r"D:\Pictures\"),
        location_fact_key(r"D:\Pictures"),
        "a trailing separator names the place named without it"
    );
    assert_eq!(
        location_fact_key(r"D:\Pictures"),
        location_fact_key(r"d:\pictures"),
        "and Windows reads two spellings of a path as one path"
    );
    assert_eq!(
        location_fact_key(r"\\?\UNC\server\share"),
        location_fact_key(r"\\server\share"),
        "the verbatim form of a share keeps its server"
    );

    // `search-ms:` URLs keep their case: the query is the query, so two searches differing in
    // case are two searches (trim, verbatim prefix, and trailing separator still apply).
    assert_ne!(
        location_fact_key("search-ms:query=Foo"),
        location_fact_key("search-ms:query=foo")
    );
}

/// Focus baseline identity is `(FocusedItemKey, frame)`: `the_focus_baseline_is_new(baseline_frame, listing_frame)` is `true` only when both frames are `Some` and differ.
/// WHY: a dialog opened over the last folder (`Ctrl`+`O`, `Alt`+`Tab`) starts with the same first row — same name and box the folder window had focused — so keyed by item alone the first `↓` lands on the baseline item, is swallowed as no key, and raises no preview.
/// CONTRACT: `None` on either side -> `false` (an unreadable frame cannot distinguish a moving listing from a failed read; a baseline recorded in no frame describes no listing to have left).
/// XREF: `src/shell/explorer_hook/focus_items.rs::the_focus_baseline_is_new`, `FocusedItemKey`, `frame_of_focused_item`.
#[test]
fn a_focus_baseline_belongs_to_the_listing_it_was_read_in() {
    assert!(
        the_focus_baseline_is_new(Some(10), Some(20)),
        "a dialog opened over the folder the baseline was read in is another listing"
    );
    assert!(
        !the_focus_baseline_is_new(Some(10), Some(10)),
        "and the same frame is the same listing, which is the case the baseline exists for"
    );

    // `None` on either side is `false`: an unreadable frame is not evidence of a move, and a
    // baseline recorded in no frame describes no listing to have left.
    for (baseline, listing) in [(None, Some(20)), (Some(10), None), (None, None)] {
        assert!(
            !the_focus_baseline_is_new(baseline, listing),
            "{baseline:?} -> {listing:?} is not a listing left"
        );
    }
}
