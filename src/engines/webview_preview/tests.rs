use super::environment::user_data_folder;
use super::host::{raises, Raise};
use super::*;
use windows::Win32::UI::WindowsAndMessaging::{
    HWND_NOTOPMOST, HWND_TOPMOST, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE, SWP_SHOWWINDOW,
    WS_EX_LAYERED, WS_EX_TRANSPARENT,
};

/// `frame_page`/`frame_html`: the document goes in an `<img>` scaled to fill the page
/// (`width:100%;height:100%;object-fit:contain`), image URL and page URL both carry `?v=42`, and
/// `conic-gradient` appears only for `Checkerboard` (a colour backdrop is the controller's).
///
/// Document name has a space and `&`: `src/paths.rs::file_url` percent-encodes the space but
/// leaves `&` raw, so `escape_attribute` must yield `&amp;` (`a%20document%20&amp;%20one.svg`) —
/// a raw `&` can start a character reference and a raw `"` would end the attribute early.
#[test]
fn the_page_draws_the_document_as_an_image_that_fills_it() {
    let folder = std::env::temp_dir().join("rust-hover-preview-frame-tests");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let document = folder.join("a document & one.svg");
    std::fs::write(
        &document,
        br#"<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"></svg>"#,
    )
    .expect("a written file");

    let (page, url) =
        frame_page(&document, 42, TransparentBackground::Black).expect("a page for a document");
    let html = std::fs::read_to_string(&page).expect("a written page");

    assert!(html.contains("width:100%;height:100%;object-fit:contain"));
    assert!(html.contains("file:///"));
    assert!(html.contains("a%20document%20&amp;%20one.svg"));
    assert!(html.contains("?v=42"));
    assert!(
        !html.contains("conic-gradient"),
        "a backdrop the controller can be given is the controller's"
    );
    assert!(url.ends_with("?v=42"));
    assert!(url.starts_with("file:///"));

    // Checkerboard is the one backdrop the controller cannot be given (single colour only), so
    // the page paints its squares (`pages.rs::checkerboard_style`).
    let (page, _) = frame_page(&document, 42, TransparentBackground::Checkerboard)
        .expect("a page for a document");
    let html = std::fs::read_to_string(&page).expect("a written page");

    assert!(html.contains("conic-gradient"));
    assert!(html.contains("#e0e0e0"));
    assert!(html.contains("background-size:32px 32px"));
}

/// `font_page`/`specimen_html`: the page embeds the font through `@font-face`
/// (`font-family:"RHPPreviewFont"`) at `?v=7`, the title from the font's `name` table ("Test
/// Family Regular"), the pangram line with `dir="auto"`, and ink from `specimen_ink` (`#f2f2f2`
/// on Black, `#1a1a1a` on Checkerboard); checkerboard squares only for Checkerboard,
/// `text-shadow` only for Transparent. Page name: `font-<bg>-<face>.html` (`font-black-0.html`).
#[test]
fn the_page_draws_the_font_with_its_own_lines_and_a_name() {
    let folder = std::env::temp_dir().join("rust-hover-preview-font-page-tests");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let font = folder.join("specimen.ttf");
    std::fs::write(&font, specimen_font()).expect("a written font");

    let (page, url) =
        font_page(&font, 7, TransparentBackground::Black, 0).expect("a page for a font");
    let html = std::fs::read_to_string(&page).expect("a written page");

    assert!(html.contains("@font-face"));
    assert!(html.contains("font-family:\"RHPPreviewFont\""));
    assert!(
        html.contains("specimen.ttf?v=7"),
        "the font is in the page as the file it is, at the version that was read"
    );
    assert!(html.contains("Test Family Regular"));
    assert!(html.contains("The quick brown fox jumps over the lazy dog."));
    assert!(
        html.contains("<p class=\"line pangram\" dir=\"auto\">"),
        "a line is drawn in its own script's direction, Arabic and Hebrew being written right to left"
    );
    assert!(html.contains("#f2f2f2"), "light ink on a black backdrop");
    assert!(
        !html.contains("conic-gradient"),
        "a backdrop the controller can be given is the controller's"
    );
    assert!(
        !html.contains("text-shadow"),
        "and so is the colour the text is drawn in"
    );
    assert!(url.ends_with("?v=7"));
    assert!(
        url.contains("font-black-0.html"),
        "the page is named for the backdrop and the face it was written for"
    );

    // The two backdrops the page owns: the squares, and the ink that reads on them.
    let (page, _) = font_page(&font, 7, TransparentBackground::Checkerboard, 0).expect("a page");
    let html = std::fs::read_to_string(&page).expect("a written page");

    assert!(html.contains("conic-gradient"));
    assert!(html.contains("#1a1a1a"), "dark ink on the light squares");

    // And the one with no backdrop to be read against: the ink carries its own shadow.
    let (page, _) = font_page(&font, 7, TransparentBackground::Transparent, 0).expect("a page");
    let html = std::fs::read_to_string(&page).expect("a written page");

    assert!(html.contains("text-shadow"));
    assert!(!html.contains("conic-gradient"));

    let _ = std::fs::remove_dir_all(&folder);
}

/// `html_page`: the wrapper embeds the file in an iframe with
/// `sandbox="allow-same-origin allow-scripts"` pointing at the escaped `file://` URL with
/// `?v=42`; no `allow-forms`, `allow-popups` or `allow-top-navigation`.
///
/// Wrapper name is `html-<bg>-<hash of target path>.html` (`path_identity`), so two targets give
/// two page names, and the URL carries the version like the other pages.
#[test]
fn the_page_a_page_of_html_is_drawn_in_is_a_sandboxed_frame_of_the_file_itself() {
    let folder = std::env::temp_dir().join("rust-hover-preview-html-page-tests");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let one = folder.join("one page.html");
    let two = folder.join("another page.html");
    std::fs::write(&one, "<!doctype html><title>one</title>").expect("a written file");
    std::fs::write(&two, "<!doctype html><title>two</title>").expect("a written file");

    let (page, url) =
        html_page(&one, 42, TransparentBackground::Black).expect("a page for a page of html");
    let html = std::fs::read_to_string(&page).expect("a written page");

    let (other_page, _) =
        html_page(&two, 42, TransparentBackground::Black).expect("a page for a page of html");
    let other_name = other_page
        .file_name()
        .expect("a named page")
        .to_string_lossy()
        .into_owned();

    assert_ne!(
        page.file_name().expect("a named page"),
        other_page.file_name().expect("a named page"),
        "two pages of html are two pages the browser has not seen, and the target is \
         hashed into the wrapper's name so one is not rewritten under the other"
    );
    assert!(
        other_name.starts_with("html-black-"),
        "the wrapper is named for the backdrop it was written for, as {other_name} is"
    );
    assert!(url.ends_with("?v=42"), "the URL carries the version");
    assert!(url.starts_with("file:///"));

    assert!(
        html.contains("sandbox=\"allow-same-origin allow-scripts\""),
        "the frame keeps its own origin, which is what keeps its stylesheets, and is \
         given script, which is the whole of what a page that draws itself can be shown by"
    );
    let target = escape_attribute(&file_url(&one).expect("a url"));
    assert!(
        html.contains(&format!("{target}?v=42")),
        "the target is the file itself, at the version that was read"
    );

    for refused in ["allow-forms", "allow-popups", "allow-top-navigation"] {
        assert!(
            !html.contains(refused),
            "{refused} is a way out of the frame, so a page previewed cannot do it"
        );
    }

    let _ = std::fs::remove_dir_all(&folder);
}

/// The looked-at refusal: every `frame_html` backdrop carries `draggable="false"` on the `<img>`
/// and `pointer-events:none` (`NO_INTERACTION_STYLE`); `specimen_html` carries
/// `pointer-events:none` and `user-select:none`; `html_page` carries neither (a running page is
/// clicked into and keeps its drags and pointer).
///
/// WHY both halves: a Chromium image drag is an engine-thread modal loop holding the pointer,
/// begun at almost the same moment the pin starts its own window drag
/// (`src/ui/preview_window/pin_drag.rs::begin_pin_drag`); the release then reaches neither owner,
/// leaving the pin holding a capture nothing releases and the drag never ending.
/// `draggable="false"` says the image is not carried off, `pointer-events:none` removes the press
/// that starts a drag, and `user-select:none` stops specimen text being swept into one.
#[test]
fn a_document_is_drawn_in_a_page_that_cannot_be_dragged_or_pointed_at() {
    let document = "file:///C:/art/a%20drawing.svg";

    // Every backdrop: the drawing markup is the same under each, and a refusal missing from one
    // would leave a drag waiting to be found.
    for background in [
        TransparentBackground::Transparent,
        TransparentBackground::Black,
        TransparentBackground::White,
        TransparentBackground::Checkerboard,
    ] {
        let html = frame_html(document, 42, background);

        let start = html
            .find("<img")
            .expect("the document is an image on the page");
        let image = &html[start..start + html[start..].find('>').expect("a closed tag") + 1];
        assert!(
            image.contains("draggable=\"false\""),
            "the drawing is not a thing the browser can begin a drag of ({background:?}): \
             {image}"
        );
        assert!(
            html.contains("pointer-events:none"),
            "and the pointer does not reach it at all, so there is no press to begin one \
             with ({background:?})"
        );
    }

    // The one interacted-with kind keeps drags and pointer, so the refusal is of pictures, not
    // the browser.
    let folder = std::env::temp_dir().join("rust-hover-preview-drag-tests");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let page_file = folder.join("a page.html");
    std::fs::write(&page_file, "<!doctype html><title>a page</title>").expect("a written page");

    let (page, _) =
        html_page(&page_file, 42, TransparentBackground::Black).expect("a page for a page of html");
    let html = std::fs::read_to_string(&page).expect("a written page");

    assert!(
        !html.contains("draggable=\"false\""),
        "a page of HTML is a program the user clicks into, and it keeps its own drags"
    );
    assert!(
        !html.contains("pointer-events:none"),
        "and the pointer still reaches it, which is what a page being worked in means"
    );

    // A specimen is looked at like a drawing, but text can be swept into a drag too:
    // `user-select:none` is the half that refuses it.
    let html = specimen_html(
        "file:///C:/art/specimen.ttf",
        7,
        TransparentBackground::Black,
        "Test Family Regular",
        &["The quick brown fox jumps over the lazy dog.".to_string()],
    );

    assert!(
        html.contains("pointer-events:none"),
        "a specimen is looked at, so the pointer does not reach it either"
    );
    assert!(
        html.contains("user-select:none"),
        "and none of its type can be swept across, which is what a drag out of text is"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `page_runs_under(renders_html, path)` is `renders_html && text_formats::is_html_extension`:
/// only `htm`/`html` run, case-insensitively (`.HTML` included), and only while `render_html` is
/// on; `.svg`, `.ttf` and `.xhtml` never run under either setting (pictures stay pictures;
/// `.xhtml` is XML on the text preview).
///
/// WHY the `renders_html` argument: the name rule is testable without taking `CONFIG`'s lock
/// (`api::page_runs` reads it via `renders_html`), so a caller/test already holding `CONFIG`
/// cannot deadlock.
#[test]
fn a_page_runs_only_under_one_of_the_two_names_a_page_goes_by() {
    for name in ["page.html", "page.htm", "some/deeper/page.HTML"] {
        assert!(
            page_runs_under(true, Path::new(name)),
            "`{name}` is a page of HTML, and a page of HTML is drawn as a page"
        );
        assert!(
            !page_runs_under(false, Path::new(name)),
            "`{name}` is markup until the tray says otherwise, and so is drawn as text"
        );
    }

    for name in ["clock.svg", "specimen.ttf", "page.xhtml"] {
        assert!(
            !page_runs_under(true, Path::new(name)),
            "`{name}` is not one of the two names a page goes by, so it is drawn and not run"
        );
        assert!(
            !page_runs_under(false, Path::new(name)),
            "`{name}` is not a page under either setting, and the switch cannot make it one"
        );
    }
}

/// `place`/`box_change` dispatch: a box change on a held document (`owed && holds`) is a window
/// move (`BoxChange::Window`); on a document still navigating (`owed && !holds`) it is want-only
/// (`BoxChange::Want`); an unchanged box or an unowed/unheld file is `BoxChange::Nothing`, even
/// when `holds` is true (shown file no longer wanted).
#[test]
fn a_box_that_changes_moves_the_window_of_the_document_the_engine_holds() {
    // Args are (owed, holds, same_box); held document, box moved -> window placement.
    assert_eq!(box_change(true, true, false), BoxChange::Window);

    // Still on its way, box moved: want only; the page lands at the newest want box
    // (`Host::show` -> `wanted_area`).
    assert_eq!(box_change(true, false, false), BoxChange::Want);

    // Box unchanged: nothing, whichever half owns it (a drag is many of these).
    assert_eq!(box_change(true, true, true), BoxChange::Nothing);
    assert_eq!(box_change(true, false, true), BoxChange::Nothing);

    // Neither owed nor held: nothing to move. A held file no longer wanted is the same answer —
    // a preview that moved on has no box for this file, and asking would take the want from the
    // file that now owns it.
    assert_eq!(box_change(false, false, false), BoxChange::Nothing);
    assert_eq!(box_change(false, true, false), BoxChange::Nothing);
}

/// Drag coalescing: `ask_place` overwrites the single `PLACED` cell and `PLACE_ASKED` keeps at
/// most one `Command::Place` outstanding, so a flood of boxes leaves the newest box and costs the
/// engine one move; `drop_placement` clears both the cell and the flag.
#[test]
fn a_drag_publishes_one_box_rather_than_a_queue_of_them() {
    /// `PLACED`'s area without consuming the cell (the engine is what takes a placement).
    fn published_area() -> Option<Area> {
        PLACED
            .lock()
            .ok()
            .and_then(|placed| placed.as_ref().map(|p| p.area))
    }

    let path = Path::new("D:/Pictures/dragged.svg");
    let area = |x: i32| Area {
        x,
        y: 40,
        width: 640,
        height: 480,
    };

    // No engine is running, so `ask_place` reaches only the `PLACED` cell — where coalescing is
    // decided — and resets `PLACE_ASKED` when its send finds nothing. The `ENGINE` lock is taken
    // in its own block: `std::sync::Mutex` is not reentrant and `ask_place` takes it again.
    PLACE_ASKED.store(false, Ordering::Release);
    drop_placement();
    {
        let Ok(engine) = ENGINE.lock() else {
            return;
        };
        assert!(
            engine.is_none(),
            "a placement needs no engine to be published into its cell"
        );
    }

    // First box is published into `PLACED` and left there (no engine to take it).
    ask_place(path, area(10), TransparentBackground::Black);
    assert_eq!(
        published_area(),
        Some(area(10)),
        "a box that changed under a held document is published for the engine to move to"
    );

    // The next two arrive while `PLACE_ASKED` is still set (a drag outrunning the engine): each
    // overwrites `PLACED`, and neither sends a command — one box, one move, no backlog.
    PLACE_ASKED.store(true, Ordering::Release);
    ask_place(path, area(20), TransparentBackground::Black);
    ask_place(path, area(30), TransparentBackground::Black);

    let published = published_area();
    assert_eq!(
        published,
        Some(area(30)),
        "a drag leaves the box the hand is at now, not a backlog of where it was"
    );

    // `take_placement` (engine side) reads the newest box and clears `PLACE_ASKED`; a flag left
    // owed would freeze every later move.
    let taken = take_placement().expect("the placement the drag left behind");
    assert_eq!(
        taken.area,
        area(30),
        "and it is the newest one, not the first"
    );
    assert_eq!(taken.path, path, "for the document the window is showing");
    assert!(
        !PLACE_ASKED.load(Ordering::Acquire),
        "taking a placement up gives back the flag that says one is owed"
    );

    // `drop_placement` (also `Host::hide`) discards the cell and the flag, so a box published
    // before a hide is not applied to the next window put up.
    drop_placement();
    ask_place(path, area(40), TransparentBackground::Black);
    drop_placement();
    assert!(
        published_area().is_none(),
        "a box published before a hide belongs to a window that is off screen"
    );
    assert!(
        !PLACE_ASKED.load(Ordering::Acquire),
        "and the ask goes with it, rather than being owed to a window that is gone"
    );
}

/// `raises(true, false)` (pinned, not holding the front): `HWND_TOPMOST` with
/// `SWP_NOACTIVATE | SWP_SHOWWINDOW`, then `HWND_NOTOPMOST` with
/// `SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE`.
///
/// WHY: `HWND_NOTOPMOST` alone is a no-op on a non-topmost window (the measured bug: with Always
/// On Top off the pin reached the foreground and its page stayed under Explorer). Claiming topmost
/// then releasing drops the window to the top of the ordinary band; the second call carries no box
/// (`SWP_NOMOVE | SWP_NOSIZE`), so the window stays where the first put it.
#[test]
fn a_pinned_page_with_always_on_top_off_is_raised_through_topmost_into_the_ordinary_band() {
    let topmost = Raise {
        insert_after: HWND_TOPMOST,
        flags: SWP_NOACTIVATE | SWP_SHOWWINDOW,
    };

    assert_eq!(
        raises(true, false),
        [
            Some(topmost),
            Some(Raise {
                insert_after: HWND_NOTOPMOST,
                flags: SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
            }),
        ],
        "topmost then notopmost, or the page is not raised at all"
    );
}

/// `raises` for hover pages and pins holding the front (`(false,false)`, `(false,true)`,
/// `(true,true)`): one `HWND_TOPMOST` call with `SWP_NOACTIVATE | SWP_SHOWWINDOW` and no second
/// call — `HWND_NOTOPMOST` is only for `pinned && !holds_front`. `SWP_SHOWWINDOW` restores a
/// window collapsed by a hide.
#[test]
fn a_page_in_the_topmost_band_is_put_there_in_one_call() {
    let one = [
        Some(Raise {
            insert_after: HWND_TOPMOST,
            flags: SWP_NOACTIVATE | SWP_SHOWWINDOW,
        }),
        None,
    ];

    for (pinned, holds_front) in [(false, false), (false, true), (true, true)] {
        assert_eq!(raises(pinned, holds_front), one, "{pinned} {holds_front}");
    }
}

/// Activation follows the document kind: a running HTML page is a program clicked into, so
/// `mouse_activate_answers(true) == MA_ACTIVATE (LRESULT(1))` and `ex_style_for` clears
/// `WS_EX_NOACTIVATE`; every other document is a picture that must leave focus in Explorer, so
/// `mouse_activate_answers(false) == MA_NOACTIVATE (LRESULT(3))` and `ex_style_for` sets
/// `WS_EX_NOACTIVATE`. `ex_style_for(..., source=true)` (pin's thumbnail picture) also adds
/// `WS_EX_LAYERED | WS_EX_TRANSPARENT`; other ex-style bits (`WS_EX_TOOLWINDOW | WS_EX_TOPMOST`)
/// are preserved. Re-applied per show/placement
/// (`src/engines/webview_preview/host.rs::Host::put_the_page_style`).
#[test]
fn the_keyboard_goes_to_a_page_that_runs_and_to_nothing_else() {
    assert_eq!(
        mouse_activate_answers(true),
        LRESULT(1),
        "MA_ACTIVATE, so a click into a page that runs reaches the page"
    );
    assert_eq!(
        mouse_activate_answers(false),
        LRESULT(3),
        "MA_NOACTIVATE, so a click on a document leaves the caret where it is"
    );

    let bare = WS_EX_TOOLWINDOW.0 as isize | WS_EX_TOPMOST.0 as isize;
    let noactivate = WS_EX_NOACTIVATE.0 as isize;
    let refusing = bare | noactivate;
    let invisible = WS_EX_LAYERED.0 as isize | WS_EX_TRANSPARENT.0 as isize;

    assert_eq!(
        ex_style_for(refusing, true, false),
        bare,
        "a page that runs is a window that can be activated, and is otherwise untouched"
    );
    assert_eq!(
        ex_style_for(bare, true, false),
        bare,
        "a style with nothing to clear is left as it is"
    );
    assert_eq!(
        ex_style_for(bare, false, false),
        refusing,
        "a document is refused activation, and the tool window and topmost are kept"
    );
    assert_eq!(
        ex_style_for(refusing, false, false),
        refusing,
        "and a window already refusing is not asked twice"
    );
    assert_eq!(
        ex_style_for(bare, false, true),
        refusing | invisible,
        "a pin's picture is invisible, click-through and refused the keyboard"
    );
    assert_eq!(
        ex_style_for(refusing | invisible, true, false),
        bare,
        "and a page that runs takes the pair off again, as it takes the refusal off"
    );
}

/// Minimal sfnt for tests: a format-12 `cmap` covering the pangram and a `name` table (ids 1 and
/// 2) naming it "Test Family" / "Regular" — everything `font_preview::probe_face` and the
/// specimen page need. All multi-byte fields are big-endian per the sfnt layout.
fn specimen_font() -> Vec<u8> {
    let mut codes: Vec<u32> = "The quick brown fox jumps over the lazy dog."
        .chars()
        .map(u32::from)
        .collect();
    codes.sort_unstable();
    codes.dedup();

    let mut cmap = Vec::new();
    cmap.extend_from_slice(&12u16.to_be_bytes()); // format
    cmap.extend_from_slice(&0u16.to_be_bytes()); // reserved
    cmap.extend_from_slice(&(16u32 + codes.len() as u32 * 12).to_be_bytes()); // length
    cmap.extend_from_slice(&0u32.to_be_bytes()); // language
    cmap.extend_from_slice(&(codes.len() as u32).to_be_bytes()); // numGroups
    for (index, code) in codes.iter().enumerate() {
        cmap.extend_from_slice(&code.to_be_bytes());
        cmap.extend_from_slice(&code.to_be_bytes());
        cmap.extend_from_slice(&(index as u32 + 1).to_be_bytes());
    }

    let mut cmap_table = Vec::new();
    cmap_table.extend_from_slice(&0u16.to_be_bytes()); // version
    cmap_table.extend_from_slice(&1u16.to_be_bytes()); // numTables
    cmap_table.extend_from_slice(&3u16.to_be_bytes()); // Windows
    cmap_table.extend_from_slice(&10u16.to_be_bytes()); // UCS-4
    cmap_table.extend_from_slice(&12u32.to_be_bytes()); // offset
    cmap_table.extend_from_slice(&cmap);

    let mut strings = Vec::new();
    let mut records = Vec::new();
    for (name_id, text) in [(1u16, "Test Family"), (2u16, "Regular")] {
        let offset = strings.len();
        for unit in text.encode_utf16() {
            strings.extend_from_slice(&unit.to_be_bytes());
        }

        records.extend_from_slice(&3u16.to_be_bytes()); // Windows
        records.extend_from_slice(&1u16.to_be_bytes()); // Unicode BMP
        records.extend_from_slice(&0x0409u16.to_be_bytes()); // English (United States)
        records.extend_from_slice(&name_id.to_be_bytes());
        records.extend_from_slice(&((strings.len() - offset) as u16).to_be_bytes());
        records.extend_from_slice(&(offset as u16).to_be_bytes());
    }

    let mut name_table = Vec::new();
    name_table.extend_from_slice(&0u16.to_be_bytes()); // format
    name_table.extend_from_slice(&2u16.to_be_bytes()); // count
    name_table.extend_from_slice(&((6 + 2 * 12) as u16).to_be_bytes()); // stringOffset
    name_table.extend_from_slice(&records);
    name_table.extend_from_slice(&strings);

    let tables: [(&[u8; 4], &[u8]); 2] = [
        (b"cmap", cmap_table.as_slice()),
        (b"name", name_table.as_slice()),
    ];
    let count = tables.len();
    let mut directory = Vec::new();
    let mut data = Vec::new();

    for (tag, table) in tables {
        directory.extend_from_slice(tag);
        directory.extend_from_slice(&0u32.to_be_bytes()); // checksum, which nothing reads
        directory.extend_from_slice(&((12 + count * 16 + data.len()) as u32).to_be_bytes());
        directory.extend_from_slice(&(table.len() as u32).to_be_bytes());
        data.extend_from_slice(table);
        while !data.len().is_multiple_of(4) {
            data.push(0);
        }
    }

    let mut font = Vec::new();
    font.extend_from_slice(b"\x00\x01\x00\x00");
    font.extend_from_slice(&(count as u16).to_be_bytes());
    font.extend_from_slice(&[0u8; 6]); // the binary-search fields
    font.extend_from_slice(&directory);
    font.extend_from_slice(&data);
    font
}

/// `environment::file_url` (delegating to `src/paths.rs::file_url`): strips the `\\?\` verbatim
/// prefix, converts `\` to `/`, escapes space, `#`, `?` and `%`, keeps a UNC server/share, and
/// returns `None` for a relative path.
#[test]
fn turns_a_verbatim_path_into_a_url_a_browser_opens() {
    for (path, expected) in [
        (r"C:\art\clock.svg", "file:///C:/art/clock.svg"),
        (r"\\?\C:\art\clock.svg", "file:///C:/art/clock.svg"),
        (r"\\?\C:\a b\c#d.svg", "file:///C:/a%20b/c%23d.svg"),
        (r"\\?\UNC\server\share\a.svg", "file://server/share/a.svg"),
        (r"\\server\share\a.svg", "file://server/share/a.svg"),
    ] {
        assert_eq!(
            file_url(Path::new(path)).as_deref(),
            Some(expected),
            "{path}"
        );
    }

    assert_eq!(file_url(Path::new(r"relative\a.svg")), None);
}

/// Ignored perf probe driven by env vars: `RHP_WEBVIEW_PROBE` (`;`-separated paths),
/// `RHP_WEBVIEW_PROBE_AREA` (`<w>x<h>`, default 800x800 at 60,60),
/// `RHP_WEBVIEW_PROBE_BACKGROUND` (`white`; default `Black`), `RHP_WEBVIEW_PROBE_HOLD_MS`
/// (default 1500). Run: `$env:RHP_WEBVIEW_PROBE = "C:\art\one.svg; C:\art\two.svg"; cargo test --release -- --ignored --nocapture webview_probe`.
/// Ignored because it shows a window and starts the WebView2 runtime.
#[test]
#[ignore = "starts the WebView2 runtime and shows a window"]
fn webview_probe() {
    let paths: Vec<PathBuf> = std::env::var("RHP_WEBVIEW_PROBE")
        .unwrap_or_default()
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
        .map(PathBuf::from)
        .collect();

    if paths.is_empty() {
        println!("set RHP_WEBVIEW_PROBE to one or more paths, separated by ';'");
        return;
    }

    println!("runtime: {:?}", runtime_version());
    println!("available: {}", is_available());

    let area = std::env::var("RHP_WEBVIEW_PROBE_AREA")
        .ok()
        .and_then(|size| {
            let (width, height) = size.split_once('x')?;
            Some(Area {
                x: 60,
                y: 60,
                width: width.trim().parse().ok()?,
                height: height.trim().parse().ok()?,
            })
        })
        .unwrap_or(Area {
            x: 60,
            y: 60,
            width: 800,
            height: 800,
        });

    for path in &paths {
        // Hide the previous document and wait until it is off screen (max 2 s), so the timing
        // below measures this document, not the last window left up.
        hide();
        let mut cleared = Duration::ZERO;
        while is_showing() && cleared < Duration::from_secs(2) {
            std::thread::sleep(Duration::from_millis(10));
            cleared += Duration::from_millis(10);
        }

        let drawn = draws(path);
        println!("{}: drawn={drawn}", path.display());

        let started = Instant::now();
        // Default Black: a probe reading the screen for drawn area needs an opaque backdrop — a
        // transparent window shows the desktop through it and reads as a full window. White is
        // for dark-stroked documents.
        let background = match std::env::var("RHP_WEBVIEW_PROBE_BACKGROUND").as_deref() {
            Ok("white") => TransparentBackground::White,
            _ => TransparentBackground::Black,
        };
        show(path, area, background);

        // Wait (max 5 s) for the engine thread to publish `is_showing`; this measures arrival,
        // not navigation time.
        let mut waited = Duration::ZERO;
        while drawn && !is_showing() && waited < Duration::from_secs(5) {
            std::thread::sleep(Duration::from_millis(20));
            waited = started.elapsed();
        }

        let timings = last_timings();
        println!(
            "  showing={} after {} ms (environment {} ms, controller {} ms, navigation {} ms)",
            is_showing(),
            started.elapsed().as_millis(),
            timings.environment_ms,
            timings.controller_ms,
            timings.navigate_ms
        );

        // Hold the window on screen (`RHP_WEBVIEW_PROBE_HOLD_MS`) so a probe that measures the
        // drawn picture (screen capture) has time to look.
        let hold = std::env::var("RHP_WEBVIEW_PROBE_HOLD_MS")
            .ok()
            .and_then(|ms| ms.trim().parse().ok())
            .unwrap_or(1500);
        std::thread::sleep(Duration::from_millis(hold));
    }

    hide();
    std::thread::sleep(Duration::from_millis(200));
    println!("after hide: showing={}", is_showing());

    shutdown();
    println!("after shutdown: showing={}", is_showing());
}

/// `environment::user_data_folder()` under `cfg(test)` uses `test_folder()`
/// (`<temp>/rust-hover-preview-tests-<pid>/webview`), never the machine's
/// `<data_local_dir>/rust-hover-preview/webview` that a real run's next start sweeps.
#[test]
fn a_tests_own_profile_folder_is_never_the_machines() {
    let folder = user_data_folder();

    let machine = directories::BaseDirs::new()
        .expect("the machine's folders")
        .data_local_dir()
        .join("rust-hover-preview")
        .join("webview");

    assert!(
        !folder.starts_with(&machine),
        "a test's profile is in a folder of the test's own, not the machine's: {}",
        folder.display()
    );
    assert!(
        folder.starts_with(std::env::temp_dir()),
        "and it is one of the tests' own: {}",
        folder.display()
    );
}
