//! Tests for a pinned text page: selection press ladder and drags, drag/find scrolling, pinned
//! `PinMenuPage::Text` commands, resize reflow, reader font scale, redraws, pinned archive pages.
//! XREF: `src/ui/preview_window/text_selection.rs`, `src/ui/preview_window/pointer.rs`,
//! `src/ui/preview_window/pin_menu.rs`, `src/ui/preview_window/load.rs`.

use super::*;

/// Guard installing a synthetic full-mode text page (`MediaType::Text`, 200x100, one empty 20-px
/// `FrameLine` with `source: (0, 0)`, `visible_lines: 2`) in `CURRENT_MEDIA`; `Drop` restores the
/// previous media. Press/menu unit tests act on `TextPreviewState::lines` only; the fake path has
/// no document behind it. XREF: `src/ui/preview_window/media_types.rs::TextPreviewState`.
pub(super) struct TextPagePutBack(Option<MediaData>);

impl TextPagePutBack {
    pub(super) fn put() -> Self {
        let was = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
        let mut media = create_loading_media(200, 100);
        media.media_type = MediaType::Text;
        media.text_state = Some(TextPreviewState {
            path: PathBuf::from("a-page-no-test-can-read.txt"),
            options: current_text_options(),
            dpi: 96,
            screen_height: TEST_SCREEN_HEIGHT,
            width: 200,
            height: 100,
            first_line: 0,
            visible_lines: 2,
            scrollable_lines: 2,
            scrollbar: None,
            dragging: false,
            // WHY one empty line: `select_all_text_preview` only checks `lines.is_empty()` and
            // writes the document-coordinate sentinel; painted runs are never inspected.
            lines: vec![text_preview::FrameLine {
                top: 0,
                height: 20,
                left: 0,
                runs: Vec::new(),
                source: (0, 0),
            }],
            selection: None,
            selecting: false,
            focused: false,
            caret: None,
            caret_goal: None,
            caret_blink: text_find_field::CaretBlink::default(),
            pending_caret: Vec::new(),
            word_drag: None,
            click_run: None,
            drag_pointer: None,
            find: FindState::default(),
        });
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = Some(media);
        }

        Self(was)
    }
}

impl Drop for TextPagePutBack {
    fn drop(&mut self) {
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            *slot = self.0.take();
        }
    }
}

/// Guard taking any standing pin out via `take_pin_for_a_test` and putting it back with
/// `stand_pin` on `Drop` (runs on panic unwind too).
/// XREF: `src/ui/preview_window/pin_window.rs::stand_pin`.
pub(super) struct PinPutBack(Option<PinnedPreview>);

impl PinPutBack {
    pub(super) fn take() -> Self {
        Self(take_pin_for_a_test())
    }
}

impl Drop for PinPutBack {
    fn drop(&mut self) {
        stand_pin(self.0.take());
    }
}

/// `CURRENT_MEDIA.text_state.selection` (document coordinates), `None` when absent or poisoned.
fn selection_now() -> Option<text_preview::Selection> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .and_then(|state| state.selection)
    })
}

/// `CURRENT_MEDIA.text_state.word_drag`: word taken by the last press 2 and kept for its drag
/// (`None` after `end_text_selection` or a press 1/3+; `begin_text_selection`).
fn word_drag_now() -> Option<text_preview::Selection> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .and_then(|state| state.word_drag)
    })
}

/// `CURRENT_MEDIA.text_state.selecting`: a selection drag is armed (`true` after presses 1-2,
/// `false` after press 3+ and `end_text_selection`).
fn selecting_now() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.selecting)
        })
        .unwrap_or(false)
}

/// `PinnedPreview::for_test()` (`picture.png` stand-in) with `content` `(100, 100, 500, 420)`.
/// Menu placement uses `pin.menu.point` in the display work area, not this box
/// (`src/ui/preview_window/pin_menu.rs::pinned_menu_paint` ->
/// `src/text/pin_chrome/menu.rs::menu_popup_from_point`).
fn a_pin_whose_menu_fits_the_screen() -> PinnedPreview {
    let mut pin = PinnedPreview::for_test();
    pin.content = (100, 100, 500, 420);
    pin
}

/// Replaces the current `TextPreviewState::lines` with one 20-px `FrameLine` for `text`: one run at
/// x = 0 with width = chars * 10 and `advances: None`, so every cell is 10 px (`x / 10` is the
/// character index under a point). Clears `selection`, `word_drag`, `selecting`, `drag_pointer` and
/// `click_run` so the next press starts a fresh click run (`begin_text_selection`).
fn put_painted_line(text: &str) {
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.lines = vec![text_preview::FrameLine {
                top: 0,
                height: 20,
                left: 0,
                runs: vec![text_preview::FrameRun {
                    x: 0,
                    width: text.chars().count() as i32 * 10,
                    text: text.to_string(),
                    advances: None,
                }],
                source: (0, 0),
            }];
            state.selection = None;
            state.word_drag = None;
            state.selecting = false;
            state.drag_pointer = None;
            state.click_run = None;
        }
    }
}

/// Second press inside `within_double_click` time/box takes the word under the pointer instead of
/// the empty caret selection of press 1, and arms a drag (`selecting = true`, `word_drag =
/// Some(word)`) that grows by whole runs (`extend_word_selection`).
/// XREF: `src/ui/preview_window/text_selection.rs::begin_text_selection`,
/// `src/text/text_preview/frame.rs::extend_word_selection`.
#[test]
fn a_second_press_on_a_word_takes_the_whole_of_it() {
    let _room = the_room_to_itself();
    let _media = TextPagePutBack::put();

    put_painted_line("hello world");

    // Middle of cell index 2 (the first `l` of "hello", third 10-px cell): x = 25, y = 10.
    assert!(
        begin_text_selection(25, 10),
        "a press on the page is the page's"
    );
    assert_eq!(
        selection_now(),
        Some(text_preview::Selection {
            anchor: (0, 3),
            caret: (0, 3),
        }),
        "a first press is an empty selection where it landed"
    );

    // Same point immediately after: `within_double_click` passes (GetDoubleClickTime and box).
    assert!(
        begin_text_selection(25, 10),
        "a second press is the page's too"
    );
    assert_eq!(
        selection_now(),
        Some(text_preview::Selection {
            anchor: (0, 0),
            caret: (0, 5),
        }),
        "and the second of the pair takes the word under the hand"
    );
    assert!(
        selecting_now(),
        "the word is the selection the hand asked for, and the drag after it is armed to grow it \
         by whole words"
    );
}

/// Click ladder at one point: press 2 takes the word, press 3 takes the whole document line
/// (`line_in`: anchor `(line, 0)`, caret `(line + 1, 0)`), press 4+ stays on the line
/// (`click_run` saturates into `(3..)`). Press 3+ sets `selecting = false`: no drag is armed, so
/// `extend_text_selection` returns `Some(false)` and the line is not cut back to a word.
/// XREF: `src/ui/preview_window/text_selection.rs::begin_text_selection`,
/// `src/text/text_preview/frame.rs::line_in`.
#[test]
fn a_third_press_on_a_word_takes_the_whole_of_the_line() {
    let _room = the_room_to_itself();
    let _media = TextPagePutBack::put();

    put_painted_line("hello world");
    let line = text_preview::Selection {
        anchor: (0, 0),
        caret: (1, 0),
    };

    assert!(
        begin_text_selection(25, 10) && begin_text_selection(25, 10),
        "the pair of presses is the page's"
    );
    assert_eq!(
        selection_now(),
        Some(text_preview::Selection {
            anchor: (0, 0),
            caret: (0, 5),
        }),
        "the second of the pair takes the word under the hand"
    );

    assert!(
        begin_text_selection(25, 10),
        "the press after that is the page's too"
    );
    assert_eq!(
        selection_now(),
        Some(line),
        "and the third of the run takes the whole line the word is on"
    );
    assert!(
        !selecting_now(),
        "nothing is armed behind a line, which is whole already"
    );

    assert_eq!(
        extend_text_selection(85, 10),
        Some(false),
        "so a hand that moves along the line is not a drag of the page's"
    );
    assert_eq!(
        selection_now(),
        Some(line),
        "and the line stays what the press took"
    );

    assert!(
        begin_text_selection(25, 10),
        "a press after the third is still the page's"
    );
    assert_eq!(
        selection_now(),
        Some(line),
        "and stays on the line, the last rung of the ladder"
    );
}

/// `word_drag` keeps the double-press word for the following drag: a hand reaching another word
/// takes that whole run (gap included), one still inside the original word leaves it whole, and
/// `end_text_selection` clears `word_drag` so the next press starts a character-wise drag.
/// XREF: `src/text/text_preview/frame.rs::extend_word_selection`,
/// `src/ui/preview_window/text_selection.rs::end_text_selection`.
#[test]
fn a_drag_after_a_double_click_grows_the_highlight_by_whole_words() {
    let _room = the_room_to_itself();
    let _media = TextPagePutBack::put();
    put_painted_line("hello world");

    // Press pair on cell index 2 (`l` of "hello"): takes "hello" and arms the word drag.
    assert!(
        begin_text_selection(25, 10) && begin_text_selection(25, 10),
        "the pair of presses is the page's"
    );

    // Middle of `r` in "world" (x = 85): a character drag would stop inside the word; the word
    // drag takes it whole.
    assert_eq!(
        extend_text_selection(85, 10),
        Some(true),
        "a drag that has left the word the press took is the page's"
    );
    assert_eq!(
        selection_now(),
        Some(text_preview::Selection {
            anchor: (0, 0),
            caret: (0, 11),
        }),
        "the word the hand has reached is taken whole, the gap before it with it"
    );

    assert_eq!(
        extend_text_selection(15, 10),
        Some(true),
        "and a hand coming back over the word is the page's too"
    );
    assert_eq!(
        selection_now(),
        Some(text_preview::Selection {
            anchor: (0, 0),
            caret: (0, 5),
        }),
        "a hand back on the word the press took leaves it whole rather than cutting it down"
    );

    assert!(end_text_selection(), "the release ends the drag");
    assert_eq!(
        word_drag_now(),
        None,
        "and the word a double click took goes with the drag it was a drag of"
    );

    // put_painted_line clears click_run, so this press is run 1 with no word_drag: the drag is
    // grown by characters.
    put_painted_line("hello world");
    assert!(
        begin_text_selection(85, 10),
        "a press on the page is the page's"
    );
    assert_eq!(
        extend_text_selection(95, 10),
        Some(true),
        "and the drag from it takes the character it has reached"
    );
    assert_eq!(
        selection_now(),
        Some(text_preview::Selection {
            anchor: (0, 9),
            caret: (0, 10),
        }),
        "which is one character wide rather than the whole word it is in"
    );
}

/// `anchor_for_press` picks the anchor for `begin_text_selection`: Shift keeps an existing
/// selection's anchor (only the caret end moves to the press), a plain press anchors at the press,
/// and Shift with nothing selected anchors at the press too.
/// XREF: `src/ui/preview_window/text_selection.rs::anchor_for_press`.
#[test]
fn a_press_with_shift_extends_the_selection_it_already_has() {
    let held = text_preview::Selection {
        anchor: (2, 3),
        caret: (4, 0),
    };

    assert_eq!(
        anchor_for_press(Some(held), true, (7, 5)),
        (2, 3),
        "a press with Shift held keeps the anchor and moves only the far end"
    );
    assert_eq!(
        anchor_for_press(Some(held), false, (7, 5)),
        (7, 5),
        "a plain press begins a selection where it landed"
    );
    assert_eq!(
        anchor_for_press(None, true, (7, 5)),
        (7, 5),
        "and a press with nothing selected has no anchor to keep"
    );
}

/// Writes `text` to `<temp>/rust-hover-preview-text-selection/<name>` and loads it via
/// `load_text_preview(..., current_text_options())` (`full_mode = pinned()`, so the caller must
/// have a pin standing for `text_state` to exist). A real file backs `text_of` copies
/// (`text_preview_clipboard_text`, `find_next`, `find_all`), unlike `TextPagePutBack`.
/// XREF: `src/ui/preview_window/load.rs::load_text_preview`,
/// `src/text/text_preview/document.rs::text_of`.
pub(super) fn a_page_of(text: &str, name: &str, width: u32, height: u32) -> Option<MediaData> {
    let folder = std::env::temp_dir().join("rust-hover-preview-text-selection");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join(name);
    std::fs::write(&path, text).expect("a written page");

    load_text_preview(
        &path,
        width,
        height,
        96,
        TEST_SCREEN_HEIGHT,
        current_text_options(),
    )
}

/// `text_preview_clipboard_text` with nothing selected expands to the whole-document sentinel
/// `(0, 0)..(usize::MAX, usize::MAX)` and copies the document (`text_of`, lines joined `\r\n`),
/// not the frame's visible lines; the pin's `Copy` row (`TextMenuRow::Copy`) uses this road.
/// XREF: `src/ui/preview_window/text_selection.rs::text_preview_clipboard_text`,
/// `src/text/text_preview/document.rs::text_of`.
#[test]
fn a_copy_with_nothing_selected_is_the_whole_page() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(PinnedPreview::for_test()));

    let Some(page) = a_page_of(
        "one\ntwo\nthree\nfour\n",
        "a-page-of-four-lines.txt",
        200,
        40,
    ) else {
        panic!("a page of text was not loaded")
    };
    let shown = page
        .text_state
        .as_ref()
        .expect("a pinned page keeps state")
        .visible_lines;
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }

    assert!(
        shown < 4,
        "the box shows less of the page than the page has, so a copy of the frame would be short"
    );
    assert_eq!(
        text_preview_clipboard_text().as_deref(),
        Some("one\r\ntwo\r\nthree\r\nfour"),
        "the copy is the whole document rather than the lines the box holds"
    );
}

/// `pinned_content_is_the_pins` is `false` while the on-screen media has `text_state`, so a text
/// page is worked edge to edge (drag selects, margins place a line-end caret, scrollbar drags)
/// and the pin's press dispatcher declines it instead of carrying the window.
/// XREF: `src/ui/preview_window/message_utils.rs::pinned_content_is_the_pins`,
/// `src/ui/preview_window/pin_input.rs::pinned_press_on`.
#[test]
fn a_press_anywhere_on_a_page_of_text_is_the_pages_own() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();

    assert!(
        !pinned_content_is_the_pins(),
        "a page of text is the page's from edge to edge, margins and all"
    );

    // pinned_press (pinned_press_on) returns false for text_state media; window_proc then routes
    // the press to the find card, scrollbar drag or begin_text_selection.
    let pin = overlay_pin((100, 100, 500, 420), PinChrome::always());
    let caption = pin.caption;
    stand_pin(Some(pin));
    assert!(
        !unsafe { pinned_press(HWND(0x1000 as *mut _), 10, caption + 10) },
        "a press inside a page of text begins a selection rather than carrying the window"
    );

    // Same media with text_state cleared (hover text page or non-text): pinned_content_is_the_pins
    // is true again, so the press is the window handle (pan or carry; pinned_press).
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        if let Some(media) = slot.as_mut() {
            media.text_state = None;
        }
    }
    assert!(
        pinned_content_is_the_pins(),
        "a kind with no text under the pointer is a handle for moving the window"
    );
}

/// Pinned `Text` menu row 0 (`TEXT_MENU_ROWS[0] = SelectAll`) runs `select_all_text_preview`:
/// selection becomes the whole-document sentinel `(0, 0)..(usize::MAX, usize::MAX)` and the
/// panel closes because `text_menu_row_press` returns `false` for commands.
/// XREF: `src/ui/preview_window/pin_menu.rs::text_menu_row_press`,
/// `src/ui/preview_window/text_selection.rs::select_all_text_preview`.
#[test]
fn a_press_on_select_all_selects_the_page_and_puts_the_menu_away() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(a_pin_whose_menu_fits_the_screen()));

    let hwnd = HWND(0x1000 as *mut _);
    unsafe { open_pin_menu(hwnd, 20, 20, PinMenuPage::Text) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the page's own menu is up")
    };

    // Middle of painted row 0 = the page's own Select All; page-own rows stand above the shared
    // bubble rows (pinned_menu_paint -> text_menu_rows).
    let (x, y) = (
        (paint.popup.panel.left + paint.popup.panel.right) / 2,
        paint.popup.rows_top + paint.popup.row_height / 2,
    );
    assert_eq!(
        pin_chrome::menu_row_at(&paint.popup, x, y),
        Some(0),
        "the point this test presses is on the menu's first row"
    );

    assert!(
        unsafe { pinned_menu_press(hwnd, x, y) },
        "a hand on the page's own command is the menu's"
    );
    assert_eq!(
        selection_now(),
        Some(text_preview::Selection {
            anchor: (0, 0),
            caret: (usize::MAX, usize::MAX),
        }),
        "the command selected the whole of what the frame shows"
    );
    assert!(
        pinned_menu_geometry().is_none(),
        "and the menu goes away with the command"
    );
}

/// `text_drag_step` while `selecting` with `drag_pointer` vertically outside the box: `y >= height`
/// -> `(scrolled_by(+3), (x, height + 1))`, `y < 0` -> `(scrolled_by(-3), (x, -1))`
/// (`TEXT_DRAG_LINES_PER_TICK = 3`, frame px; target clamped to `0..=max_first_line()`); inside the
/// box, not selecting or no pointer -> `None` (x untested, so a sideways drag does not scroll).
/// `step_text_drag_selection` scrolls to the returned line then extends to the edge point.
/// XREF: `src/ui/preview_window/pointer.rs::text_drag_step`.
#[test]
fn a_drag_carried_past_the_edge_of_a_page_keeps_selecting() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(PinnedPreview::for_test()));

    let lines: String = (0..40).map(|n| format!("line {n}\n")).collect();
    let Some(page) = a_page_of(&lines, "a-page-of-forty-lines.txt", 240, 80) else {
        panic!("a page of text was not loaded")
    };
    let (height, reachable) = page
        .text_state
        .as_ref()
        .map(|state| (state.height as i32, state.max_first_line()))
        .expect("a pinned page keeps state");
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }
    assert!(
        reachable > 0,
        "the page is longer than the box, so there is somewhere for a drag to follow it to"
    );

    // Writes the state a live drag leaves (selecting, drag_pointer, first_line) directly, as
    // extend_text_selection / scroll_text_preview would see it.
    let drag = |selecting: bool, pointer: Option<(i32, i32)>, first_line: usize| {
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            if let Some(state) = slot.as_mut().and_then(|media| media.text_state.as_mut()) {
                state.selecting = selecting;
                state.drag_pointer = pointer;
                state.first_line = first_line;
            }
        }
    };

    drag(false, Some((10, height + 5)), 0);
    assert_eq!(
        text_drag_step(),
        None,
        "nothing is following a pointer that is not dragging"
    );

    drag(true, Some((10, height / 2)), 0);
    assert_eq!(
        text_drag_step(),
        None,
        "and a pointer inside the box is a place the page is already showing"
    );

    drag(true, Some((10, height + 5)), 0);
    assert_eq!(
        text_drag_step(),
        Some((3, (10, height + 1))),
        "a drag below the box takes the page three lines on and grows the selection to the line \
         that comes back at the bottom"
    );

    drag(true, Some((10, -5)), 6);
    assert_eq!(
        text_drag_step(),
        Some((3, (10, -1))),
        "one above it takes the page three lines back from where it stands, to the line at the top"
    );

    drag(true, Some((10, -5)), 1);
    assert_eq!(
        text_drag_step(),
        Some((0, (10, -1))),
        "and a drag past the top of the document asks for the line it is already on, so only the \
         selection grows"
    );
}

/// `find_next_in_text_preview`: finds the next occurrence of the selection's first-line text
/// (`text_preview::find_next`: single-line selection = selected text, multi-line = from start to
/// line end; exact case-sensitive match, wraps around the document), writes
/// `state.selection = Some(found)` and repaints or scrolls to it (`show_found_in_text_preview`).
/// No other occurrence -> returns without touching the page (no jump to the top).
/// XREF: `src/ui/preview_window/text_selection.rs::find_next_in_text_preview`,
/// `src/text/text_preview/document.rs::find_next`.
#[test]
fn a_find_takes_the_page_to_the_next_place_its_selection_appears() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(PinnedPreview::for_test()));

    // 40 lines, " needle here" only on lines 5 and 12; the box fits the top (reachable > 0), so
    // line 12 is off-screen and the find must scroll to it.
    let text: String = (0..40)
        .map(|n| {
            format!(
                "line {n}{}\n",
                if n == 5 || n == 12 {
                    " needle here"
                } else {
                    ""
                }
            )
        })
        .collect();
    let Some(page) = a_page_of(&text, "a-page-with-needles.txt", 240, 60) else {
        panic!("a page of text was not loaded")
    };
    let reachable = page
        .text_state
        .as_ref()
        .map(|state| state.max_first_line())
        .expect("a pinned page keeps state");
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }
    assert!(
        reachable > 0,
        "the page is longer than the box, so a find has a page to take somewhere"
    );

    let hwnd = HWND(0x1000 as *mut _);
    let needle = |line: usize, from: usize| text_preview::Selection {
        anchor: (line, from),
        caret: (line, from + 6),
    };
    let select = |selection: text_preview::Selection| {
        if let Ok(mut slot) = CURRENT_MEDIA.lock() {
            if let Some(state) = slot.as_mut().and_then(|media| media.text_state.as_mut()) {
                state.selection = Some(selection);
            }
        }
    };
    let page_now = || {
        CURRENT_MEDIA.lock().ok().and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| (state.selection, state.first_line, state.visible_lines))
        })
    };

    // Selection over the first "needle" (line 5, chars 7..13), as a double press leaves it.
    select(needle(5, 7));

    unsafe { find_next_in_text_preview(hwnd) };
    let (selection, first_line, visible) = page_now().expect("a pinned page keeps state");
    assert_eq!(
        selection,
        Some(needle(12, 8)),
        "the next needle is the one twelve lines down"
    );
    assert!(
        (first_line..first_line + visible).contains(&12),
        "and the page was taken to a box that shows it, which is re-laid out for the width it was \
         found at"
    );

    unsafe { find_next_in_text_preview(hwnd) };
    assert_eq!(
        page_now().and_then(|page| page.0),
        Some(needle(5, 7)),
        "and from the last of them the search wraps round to the first"
    );

    // Selection on "line 0" (occurs once): find_next returns None, so the page state is unchanged.
    select(text_preview::Selection {
        anchor: (0, 0),
        caret: (0, 6),
    });
    let before = page_now();
    unsafe { find_next_in_text_preview(hwnd) };
    assert_eq!(
        page_now(),
        before,
        "a fruitless find leaves the page exactly as it was"
    );
}

/// Pinned `Text` menu row 3 (`TEXT_MENU_ROWS[3] = FindNext`) answers on the spot through
/// `find_next_in_text_preview` (find bar closed): the page selection moves to the next occurrence
/// (`needle` on line 2, chars 2..8); `text_menu_row_press` returns `false`, closing the panel.
/// XREF: `src/ui/preview_window/pin_menu.rs::text_menu_row_press`.
#[test]
fn a_press_on_the_pages_find_next_row_takes_the_page_to_the_next_place() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(a_pin_whose_menu_fits_the_screen()));

    let text = "needle here\nnothing\na needle again\n";
    let Some(page) = a_page_of(text, "a-page-with-two-needles.txt", 240, 80) else {
        panic!("a page of text was not loaded")
    };
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }
    let needle = |line: usize, from: usize| text_preview::Selection {
        anchor: (line, from),
        caret: (line, from + 6),
    };
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        if let Some(state) = slot.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.selection = Some(needle(0, 0));
        }
    }

    let hwnd = HWND(0x1000 as *mut _);
    unsafe { open_pin_menu(hwnd, 20, 20, PinMenuPage::Text) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the page's own menu is up")
    };

    // Painted row 3 = TEXT_MENU_ROWS[3] (FindNext); Select All, Copy and Find are rows 0..=2.
    let (x, y) = (
        (paint.popup.panel.left + paint.popup.panel.right) / 2,
        paint.popup.rows_top + paint.popup.row_height * 3 + paint.popup.row_height / 2,
    );
    assert_eq!(
        pin_chrome::menu_row_at(&paint.popup, x, y),
        Some(3),
        "the point this test presses is on the fourth of the page's own rows"
    );

    assert!(
        unsafe { pinned_menu_press(hwnd, x, y) },
        "a hand on the page's own command is the menu's"
    );
    assert_eq!(
        selection_now(),
        Some(needle(2, 2)),
        "the command found the next place the selection appears"
    );
}

/// Pinned `Text` menu row 2 (`TEXT_MENU_ROWS[2] = Find`) calls `text_find::open_text_find` then
/// `text_find::settle` (same entry as polled `Ctrl`+`F`): opens the bar with the query kept from
/// the last session ("ne") selected, and queues `SearchAgain`.
/// XREF: `src/ui/preview_window/pin_menu.rs::text_menu_row_press`,
/// `src/ui/preview_window/text_find.rs::open_text_find`.
#[test]
fn a_press_on_the_pages_find_row_opens_the_bar_it_names() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(a_pin_whose_menu_fits_the_screen()));

    let text = "needle here
nothing
a needle again
";
    let Some(page) = a_page_of(text, "a-page-found-from-the-menu.txt", 240, 80) else {
        panic!("a page of text was not loaded")
    };
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }

    // Query "ne" typed into the bar, settled, then FindEdit::Close settled: bar closed, query kept
    // (FindEdit::Close keeps the query).
    let hwnd = HWND(0x1000 as *mut _);
    text_find::open_text_find();
    text_find::note(FindEdit::Typed('n'));
    text_find::note(FindEdit::Typed('e'));
    unsafe { text_find::settle(hwnd) };
    text_find::note(FindEdit::Close);
    unsafe { text_find::settle(hwnd) };
    assert!(
        !text_find::is_open(),
        "the bar is away before the row is pressed"
    );

    unsafe { open_pin_menu(hwnd, 20, 20, PinMenuPage::Text) };
    let Some(paint) = pinned_menu_geometry() else {
        panic!("the page's own menu is up")
    };

    // Painted row 2 = TEXT_MENU_ROWS[2] (Find); Select All and Copy above, Find Next below.
    let (x, y) = (
        (paint.popup.panel.left + paint.popup.panel.right) / 2,
        paint.popup.rows_top + paint.popup.row_height * 2 + paint.popup.row_height / 2,
    );
    assert_eq!(
        pin_chrome::menu_row_at(&paint.popup, x, y),
        Some(2),
        "the point this test presses is on the third of the page's own rows"
    );

    assert!(
        unsafe { pinned_menu_press(hwnd, x, y) },
        "a hand on the page's own command is the menu's"
    );
    assert!(text_find::is_open(), "the row opened the bar");

    let query = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .map(|state| state.find.field.text().to_string())
    });
    assert_eq!(
        query.as_deref(),
        Some("ne"),
        "at the query the bar was closed with rather than at nothing"
    );
}

/// `text_size_after_notches` walks `FONT_SIZE_CHOICES` (tray `Text -> Font Size`, sorted
/// 400..=70): one step per notch to the nearest strictly larger/smaller choice, so a config
/// percent between choices (133) steps to the adjacent choice in the wheel's direction (150/125);
/// notches past either end (400 up, 70 down) leave the size unchanged.
/// XREF: `src/ui/preview_window/pointer.rs::text_size_after_notches`,
/// `src/shell/tray/ids.rs::FONT_SIZE_CHOICES`.
#[test]
fn a_ctrl_wheel_steps_through_the_sizes_the_tray_offers() {
    assert_eq!(
        text_size_after_notches(125, 1),
        150,
        "one notch up is the next size the tray lists"
    );
    assert_eq!(
        text_size_after_notches(150, -1),
        125,
        "and one notch down is the one below it"
    );
    assert_eq!(
        text_size_after_notches(100, 2),
        125,
        "a turn of two notches is two steps"
    );
    assert_eq!(
        text_size_after_notches(133, 1),
        150,
        "a size between two steps goes to the next one up"
    );
    assert_eq!(
        text_size_after_notches(133, -1),
        125,
        "and to the next one down the other way"
    );
    assert_eq!(
        text_size_after_notches(400, 3),
        400,
        "the largest size has nowhere larger to go"
    );
    assert_eq!(
        text_size_after_notches(70, -3),
        70,
        "and neither has the smallest"
    );
}

/// `step_pinned_text_size(hwnd, 1)` reads `reader_text_size()` (page's
/// `options.font_scale_percent` = 125), steps to 150 and `redraw_pinned_page(hwnd, Some(150))`
/// re-renders in the same 240x80 box keeping `first_line` 8 and the selection; at the list end
/// (400 + 1) `percent == size`, so no redraw happens.
/// XREF: `src/ui/preview_window/pointer.rs::step_pinned_text_size`,
/// `src/ui/preview_window/pointer.rs::redraw_pinned_page`.
#[test]
fn a_control_wheel_draws_a_pinned_page_again_at_another_size() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(PinnedPreview::for_test()));

    let folder = std::env::temp_dir().join("rust-hover-preview-text-selection");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-to-zoom.txt");
    std::fs::write(
        &path,
        (0..40).map(|n| format!("line {n}\n")).collect::<String>(),
    )
    .expect("a written page");

    let options = TextPreviewOptions {
        font_scale_percent: 125,
        ..current_text_options()
    };
    let Some(page) = load_text_preview(&path, 240, 80, 96, TEST_SCREEN_HEIGHT, options) else {
        panic!("a page of text was not loaded")
    };
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }

    // Reader state: a two-line selection (3, 0)..(5, 4) and first_line 8, both to be kept.
    let selected = text_preview::Selection {
        anchor: (3, 0),
        caret: (5, 4),
    };
    let (before_height, before_width) = {
        let mut slot = CURRENT_MEDIA.lock().expect("the media slot");
        let media = slot.as_mut().expect("the page the test put there");
        let state = media
            .text_state
            .as_mut()
            .expect("a pinned page keeps state");
        state.first_line = 8;
        state.selection = Some(selected);

        (
            state.lines.first().expect("a line of the page").height,
            state.width,
        )
    };

    let hwnd = HWND(0x1000 as *mut _);
    unsafe { step_pinned_text_size(hwnd, 1) };

    let (percent, height, first_line, selection, width) = {
        let slot = CURRENT_MEDIA.lock().expect("the media slot");
        let media = slot.as_ref().expect("the page");
        let state = media
            .text_state
            .as_ref()
            .expect("a pinned page keeps state");

        (
            state.options.font_scale_percent,
            state.lines.first().expect("a line of the page").height,
            state.first_line,
            state.selection,
            state.width,
        )
    };

    assert_eq!(
        percent, 150,
        "the page is drawn at the next size the tray lists"
    );
    assert!(
        height > before_height,
        "and it is drawn larger: the glyphs are the size that changed rather than the box"
    );
    assert_eq!(
        width, before_width,
        "the page keeps the box it was drawn in, because a pin's box is the user's"
    );
    assert_eq!(
        (first_line, selection),
        (8, Some(selected)),
        "and where the reader was and what they had selected are kept, reflowed into it"
    );

    // A notch back returns to 125 (the size it came from); the size lives on
    // `TextPreviewState.options`.
    let size_now = || {
        CURRENT_MEDIA.lock().ok().and_then(|slot| {
            slot.as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.options.font_scale_percent)
        })
    };

    unsafe { step_pinned_text_size(hwnd, -1) };
    assert_eq!(
        size_now(),
        Some(125),
        "a notch the other way is the size it was drawn at before"
    );

    // At 400 (max choice) a further notch leaves the size unchanged: step_pinned_text_size skips
    // the redraw.
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        if let Some(state) = slot.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.options.font_scale_percent = 400;
        }
    }
    unsafe { step_pinned_text_size(hwnd, 1) };
    assert_eq!(
        size_now(),
        Some(400),
        "the largest size is where the scale stops"
    );
}

/// `keep_text_place` copies `first_line`, `selection` and `options.font_scale_percent` from the
/// page in `CURRENT_MEDIA` onto a replacement `MediaData`; here the replacement is loaded at
/// `current_text_options()` (configuration scale) and the carry restores the reader's 200 and
/// `first_line` 4. Box changes do not use this carry (`relayout_text_for_the_box` redraws the
/// same media at its own options; `relayout_pinned_media` returns `None` for `Text` on
/// `PinRelayoutRoad::BoxChange`); carriers are `take_pin_relayout` on `PinRelayoutRoad::TakeUp`
/// (hover-to-pin, walk step onto another file). Without it a walked-to document opens at line 0.
/// XREF: `src/ui/preview_window/pin_install.rs::keep_text_place`.
#[test]
fn a_page_laid_out_again_keeps_the_size_the_reader_put_it_to() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    // load_text_preview -> painted_text_media builds text_state only when options.full_mode;
    // current_text_options sets full_mode = pinned(), so the pin must stand for a state to exist.
    stand_pin(Some(PinnedPreview::for_test()));

    let folder = std::env::temp_dir().join("rust-hover-preview-text-selection");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-put-to-a-size.txt");
    std::fs::write(
        &path,
        (0..40).map(|n| format!("line {n}\n")).collect::<String>(),
    )
    .expect("a written page");

    // Page as the reader left it: font_scale_percent 200, then first_line set to 4 below.
    let sized = TextPreviewOptions {
        font_scale_percent: 200,
        ..current_text_options()
    };
    let Some(page) = load_text_preview(&path, 240, 120, 96, TEST_SCREEN_HEIGHT, sized) else {
        panic!("a page of text was not loaded")
    };
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        if let Some(state) = slot.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.first_line = 4;
        }
    }

    // Stand-in replacement loaded at the configuration's scale (current_text_options()) rather
    // than the reader's: keep_text_place must restore 200 and first_line 4 onto it.
    let Some(relaid) = load_text_preview(
        &path,
        320,
        160,
        96,
        TEST_SCREEN_HEIGHT,
        current_text_options(),
    ) else {
        panic!("the page was not laid out again")
    };
    assert_ne!(
        relaid
            .text_state
            .as_ref()
            .map(|state| state.options.font_scale_percent),
        Some(200),
        "the relayout read the configuration rather than the pin, which is the value to carry over"
    );

    let kept = keep_text_place(relaid);
    let state = kept.text_state.as_ref().expect("a pinned page keeps state");
    assert_eq!(
        state.options.font_scale_percent, 200,
        "the size the reader chose is carried onto the page laid out again"
    );
    assert_eq!(
        state.first_line, 4,
        "and so is the place in the document, which is what the same carry is for"
    );
}

/// One resize drag step: stands a `PinDrag` with `action: Resize(edge_)`, `from = cursor -
/// (dx, dy)` (so the live cursor reads as `(dx, dy)` from the press point), `window =
/// pin.window_box()`, `delivered: true`, `carried: (i32::MIN, i32::MIN)`; calls `apply_pin_drag`,
/// returns the resulting `pin.content` and clears `dragging`.
/// XREF: `src/ui/preview_window/pin_geometry.rs::apply_pin_drag`.
fn a_hand_pulls(edge_: PinResize, dx: i32, dy: i32) -> ScreenRegion {
    let at = cursor_screen_point().expect("the pointer is somewhere on the desktop");
    let window = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.window_box()))
        .expect("a pin up");

    with_pin(|pin| {
        pin.dragging = Some(PinDrag {
            from: (at.0 - dx, at.1 - dy),
            window,
            action: PinDragAction::Resize(edge_),
            delivered: true,
            carried: (i32::MIN, i32::MIN),
        });
    });
    unsafe { apply_pin_drag(HWND(0x1000 as *mut _)) };

    let after = pin_state()
        .and_then(|pinned| pinned.pin().map(|pin| pin.content))
        .expect("a pin up");
    with_pin(|pin| pin.dragging = None);
    after
}

/// Snapshot of the pinned page in `CURRENT_MEDIA`: `((state.width, state.height)`,
/// `(frames[0].width, frames[0].height)`, `lines[0].height`, `options.font_scale_percent`,
/// `first_line`, `visible_lines)`. Resize checks expect the size and place fields kept;
/// `visible_lines` changes with box height.
/// XREF: `src/ui/preview_window/media_types.rs::TextPreviewState`.
fn the_page_now() -> ((u32, u32), (u32, u32), i32, u32, usize, usize) {
    let slot = CURRENT_MEDIA.lock().expect("the media slot");
    let media = slot.as_ref().expect("the page the test put there");
    let state = media
        .text_state
        .as_ref()
        .expect("a pinned page keeps state");

    (
        (state.width, state.height),
        (media.frames[0].width, media.frames[0].height),
        state.lines.first().expect("a line of the page").height,
        state.options.font_scale_percent,
        state.first_line,
        state.visible_lines,
    )
}

/// `source.0` of the last painted `TextPreviewState::lines` row (document line reached): a wider
/// box wraps each document line into fewer frame rows, so more document lines fit the same height.
/// GOTCHA: a truncated document's overflow note row has `source.0` = next unplaced line
/// (`FrameLine::source`); a pinned full-mode page normally has no note row.
fn the_page_reaches_now() -> usize {
    let slot = CURRENT_MEDIA.lock().expect("the media slot");

    slot.as_ref()
        .and_then(|media| media.text_state.as_ref())
        .and_then(|state| state.lines.last().map(|line| line.source.0))
        .expect("a line of the page")
}

/// A pinned text page is laid out again for the box a resize drag takes it to: same letters at
/// the same `font_scale_percent`, reflowed into the new box (taller box -> more lines; wider box
/// -> fewer wrapped rows and more document lines reached). `apply_pin_drag` calls
/// `relayout_text_for_the_box(content)` on every resize step; every other kind keeps its decoded
/// frame scaled into the band by `compose_media_into_band` until a settled decode.
/// `pin.frame = PinFrame::Free`, `overlay = false`, `zoom = None` mirror what `pin_frame` and
/// `pin_overlay_chrome` give Text/Archive/Peazip (chrome bands, not overlay).
/// XREF: `src/ui/preview_window/pointer.rs::relayout_text_for_the_box`,
/// `src/ui/preview_window/pin_geometry.rs::{pin_frame, apply_pin_drag}`.
#[test]
fn a_page_is_drawn_again_for_the_box_the_hand_took_it_to_and_a_picture_is_not() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();

    let folder = std::env::temp_dir().join("rust-hover-preview-text-selection");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-a-hand-resizes.txt");
    std::fs::write(
        &path,
        // 60 long lines (six repetitions of "of a page a hand resizes ") wrap in the 240-720 px
        // boxes below, so width as well as height decides how many document lines fit.
        (0..60)
            .map(|n| format!("line {n} {}\n", "of a page a hand resizes ".repeat(6)))
            .collect::<String>(),
    )
    .expect("a written page");

    // Pin in a 240x120 box inside `work_area_at(100, 100)` with Text page chrome: `PinFrame::Free`
    // (each edge resizes alone), `overlay: false` (chrome bands, not over media), `zoom: None`
    // (`pin_frame`, `pin_overlay_chrome`).
    let room = work_area_at(100, 100);
    let box_ = (
        room.left + 200,
        room.top + 200,
        room.left + 440,
        room.top + 320,
    );
    let mut pin = PinnedPreview::for_test();
    pin.content = box_;
    pin.frame = PinFrame::Free;
    pin.overlay = false;
    pin.zoom = None;
    stand_pin(Some(pin));

    // Page at `font_scale_percent` 125 and `first_line` 6 (set below); the resize must keep both.
    let options = TextPreviewOptions {
        font_scale_percent: 125,
        ..current_text_options()
    };
    let Some(page) = load_text_preview(&path, 240, 120, 96, TEST_SCREEN_HEIGHT, options) else {
        panic!("a page of text was not loaded")
    };
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        if let Some(state) = slot.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.first_line = 6;
        }
    }

    let (_, _, line_height, _, _, lines_on_screen) = the_page_now();

    // Right edge pulled +80: box becomes 320x120 and the page is re-rendered at 320x120 (state and
    // `frames[0]`), same line height/scale/first_line/visible_lines; `compose_media_into_band`
    // takes the row-for-row road once source == band.
    assert_eq!(
        a_hand_pulls(edge(false, false, true, false), 80, 0),
        (box_.0, box_.1, box_.2 + 80, box_.3),
        "the edge under the hand is the edge that moved"
    );
    assert_eq!(
        the_page_now(),
        ((320, 120), (320, 120), line_height, 125, 6, lines_on_screen),
        "a wider box is the same page at the same size and the same place in the document, drawn \
         again for the box the hand has taken it to"
    );

    // Bottom edge pulled +180: taller box holds more lines (`visible_lines` grows), same line
    // height, scale 125 and `first_line` 6.
    assert_eq!(
        a_hand_pulls(edge(false, false, false, true), 0, 180),
        (box_.0, box_.1, box_.2 + 80, box_.3 + 180)
    );
    let (_, _, taller_line_height, size, first_line, taller_lines) = the_page_now();
    assert!(
        taller_lines > lines_on_screen,
        "a taller box holds more lines of the page: {taller_lines} against {lines_on_screen}"
    );
    assert_eq!(
        (taller_line_height, size, first_line),
        (line_height, 125, 6),
        "and they are the size the reader put the page to, at the place in the document they were at"
    );

    // Right edge pulled +400: wider box wraps long lines into fewer frame rows, so the last
    // reached document line is higher (`the_page_reaches_now`) at the same line height, scale and
    // `first_line`; `frames[0]` matches the new box.
    let reached = the_page_reaches_now();
    let wide = a_hand_pulls(edge(false, false, true, false), 400, 0);
    let (w, h) = (
        (wide.2 - wide.0).max(1) as u32,
        (wide.3 - wide.1).max(1) as u32,
    );
    assert!(
        w > 320,
        "the box is wider than the one the bottom edge was pulled out of: {w} pixels"
    );
    let ((drawn_w, drawn_h), (frame_w, frame_h), wider_line_height, size, first_line, _) =
        the_page_now();
    let wider_reached = the_page_reaches_now();
    assert_eq!(
        ((drawn_w, drawn_h), (frame_w, frame_h)),
        ((w, h), (w, h)),
        "a wider box is the page drawn again for it, row for row"
    );
    assert!(
        wider_reached > reached,
        "and it holds more of the document than the same box unwrapped would: {} against \
         {reached} lines of the file",
        wider_reached
    );
    assert_eq!(
        (wider_line_height, size, first_line),
        (line_height, 125, 6),
        "with the letters and the place in the document untouched by the width"
    );

    // Guard: same drag on a `StaticImage` 240x120. `relayout_text_for_the_box` no-ops (no
    // `text_state`), so `pin.content` changes while `frames[0]` stays 240x120;
    // `compose_media_into_band` resamples it into the band.
    let mut pin = PinnedPreview::for_test();
    pin.content = box_;
    stand_pin(Some(pin));

    let mut picture = create_loading_media(240, 120);
    picture.media_type = MediaType::StaticImage;
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(picture);
    }

    assert_ne!(
        a_hand_pulls(edge(false, false, true, false), 80, 0),
        box_,
        "the box of a picture is the one the hand dragged too"
    );
    let slot = CURRENT_MEDIA.lock().expect("the media slot");
    let picture = slot.as_ref().expect("the picture the test put there");
    assert_eq!(
        (picture.frames[0].width, picture.frames[0].height),
        (240, 120),
        "a picture under a hand is the frame it was decoded as, and only a page is drawn again"
    );
}

/// `relayout_text_for_the_box` re-lays out a pinned page when `pinned_screen_height()` differs
/// from `state.screen_height`, even with an unchanged box: glyph scale is
/// `screen_height / TEXT_FONT_REFERENCE_HEIGHT * percent / 100` (`TextMetrics::for_screen_height`),
/// so the same 240x120 box draws a taller line on a 2160-px display than at 1440.
/// XREF: `src/ui/preview_window/pointer.rs::relayout_text_for_the_box`,
/// `src/text/text_paint.rs::TextMetrics::for_screen_height`.
#[test]
fn a_pinned_page_is_laid_out_again_at_the_screen_height_it_was_carried_to() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(PinnedPreview::for_test()));

    let folder = std::env::temp_dir().join("rust-hover-preview-text-selection");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-carried-between-displays.txt");
    std::fs::write(
        &path,
        (0..40).map(|n| format!("line {n}\n")).collect::<String>(),
    )
    .expect("a written page");

    let options = current_text_options();
    let Some(page) = load_text_preview(&path, 240, 120, 96, 1_440, options) else {
        panic!("a page of text was not loaded")
    };
    let before = page
        .text_state
        .as_ref()
        .expect("a pinned page keeps state")
        .lines[0]
        .height;
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }

    // Pin moved to a 2160-px display: `pin.screen_height = 2_160`, same `(0, 0, 240, 120)` box.
    if let Some(mut pinned) = pin_state() {
        if let Some(pin) = pinned.pin_mut() {
            pin.screen_height = 2_160;
        }
    }
    relayout_text_for_the_box((0, 0, 240, 120));

    let (screen_height, after, (width, height)) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media.as_ref().and_then(|media| {
                media.text_state.as_ref().map(|state| {
                    (
                        state.screen_height,
                        state.lines[0].height,
                        (state.width, state.height),
                    )
                })
            })
        })
        .expect("the page after the move");
    assert_eq!(
        screen_height, 2_160,
        "the page remembers the screen height it was drawn at"
    );
    assert!(
        after > before,
        "the same box draws the same percentage in more pixels on the 4K screen: {after} vs {before}"
    );
    assert_eq!(
        (width, height),
        (240, 120),
        "and the window is the box it already was"
    );
}

/// `pin_media_load` samples `reader_text_size()`
/// (`CURRENT_MEDIA.text_state.options.font_scale_percent`) on the calling thread before spawning
/// and passes it to `load_media`, whose Text arm overrides the configured `font_scale_percent`: a
/// pin-asked load while a text page is on screen (TakeUp / walk step) lands at the reader's 200
/// and line height, not the configuration's.
///
/// Only `pin_media_load` passes that size (`load_media`'s `text_font_scale_percent`): hover loads
/// pass `None` (`src/ui/preview_window/load_dispatch.rs::load_media_of_kind`), and
/// `reader_text_size()` is `None` when the on-screen media has no `text_state` (picture, no media),
/// so those loads use `current_text_options()`.
/// XREF: `src/ui/preview_window/pin_install.rs::{pin_media_load, reader_text_size}`,
/// `src/ui/preview_window/load_dispatch.rs::load_media_of_kind`.
#[test]
fn a_page_laid_out_again_is_loaded_at_the_size_the_reader_put_it_to() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(PinnedPreview::for_test()));

    let folder = std::env::temp_dir().join("rust-hover-preview-text-selection");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-laid-out-again.txt");
    std::fs::write(
        &path,
        (0..120).map(|n| format!("line {n}\n")).collect::<String>(),
    )
    .expect("a written page");

    // Page at `reader_size` 200 (`assert_ne` against `current_text_options().font_scale_percent`):
    // a pin load must land at 200; a hover load would not.
    let reader_size = 200;
    let options = TextPreviewOptions {
        font_scale_percent: reader_size,
        ..current_text_options()
    };
    assert_ne!(
        current_text_options().font_scale_percent,
        reader_size,
        "the configuration's own size has to be another one for this to say anything"
    );
    let Some(page) = load_text_preview(&path, 240, 120, 96, TEST_SCREEN_HEIGHT, options) else {
        panic!("a page of text was not loaded")
    };
    let sized_line = page
        .text_state
        .as_ref()
        .expect("a pinned page keeps state")
        .lines[0]
        .height;
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }

    // A pin-asked `pin_media_load` (`FitToScreen`, 400x300, resume 0, remember true — the
    // `PinLoad::start` road for a walk step / hover adoption).
    let answer = pin_media_load(
        &path,
        400,
        300,
        96,
        TEST_SCREEN_HEIGHT,
        PreviewScale::FitToScreen,
        0,
        Arc::new(AtomicBool::new(false)),
        true,
    );
    let Some(relaid) = answer
        .recv_timeout(Duration::from_secs(5))
        .expect("the load answered")
    else {
        panic!("the page was not laid out again")
    };

    let state = relaid
        .text_state
        .as_ref()
        .expect("a pinned page keeps state");
    assert_eq!(
        state.options.font_scale_percent, reader_size,
        "the page is loaded at the size the reader put it to rather than at the configuration's"
    );
    assert_eq!(
        (state.width, state.height),
        (400, 300),
        "and at the box it was asked for, which is the one the window has"
    );
    assert_eq!(
        state.lines[0].height, sized_line,
        "so what it is drawn with is the reader's own letters: a page loaded at the configuration's \
         size would have come back at half this line height"
    );

    // `CURRENT_MEDIA` cleared: `reader_text_size()` is `None`, so `pin_media_load` falls back to
    // `current_text_options()` (configuration scale) — same for a hover or a pin on non-text media.
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = None;
    }
    let answer = pin_media_load(
        &path,
        400,
        300,
        96,
        TEST_SCREEN_HEIGHT,
        PreviewScale::FitToScreen,
        0,
        Arc::new(AtomicBool::new(false)),
        true,
    );
    let Some(plain) = answer
        .recv_timeout(Duration::from_secs(5))
        .expect("the load answered")
    else {
        panic!("the page was not laid out again")
    };
    assert_eq!(
        plain
            .text_state
            .as_ref()
            .expect("a pinned page keeps state")
            .options
            .font_scale_percent,
        current_text_options().font_scale_percent,
        "a load with no page of the reader's own to carry the size off is the configuration's"
    );
}

/// Test guard over `crate::CONFIG.theme`: `stood_at` sets it and `Drop` restores the previous
/// value (panic-safe), same pattern as `CardFontSettings`.
/// XREF: `src/ui/preview_window/tests/pin_cards.rs::CardFontSettings`.
struct ThemeSetting(TextTheme);

impl ThemeSetting {
    fn stood_at(theme: TextTheme) -> Self {
        let mut config = crate::CONFIG.lock().expect("the configuration");
        let was = Self(config.theme);
        config.theme = theme;
        was
    }
}

impl Drop for ThemeSetting {
    fn drop(&mut self) {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.theme = self.0;
        }
    }
}

/// Theme and Markdown mode are baked into the page frame, so `redraw_pinned_page(hwnd, None)`
/// rebuilds `TextPreviewOptions` from `current_text_options()` (new theme/markdown_mode), keeping
/// the page's own `font_scale_percent` (reader's 200), `first_line` and selection, and re-renders
/// via `render_scrolled`.
///
/// `font_scale` `Some(percent)` overrides the page's size (tray `Text -> Font Size` via
/// `TrayTextSize`, or Ctrl+wheel via `step_pinned_text_size`); the reader's size becomes that
/// pick. A hover is not redrawn: `redraw_pinned_page` returns early when `!pinned()`.
/// XREF: `src/ui/preview_window/pointer.rs::redraw_pinned_page`.
#[test]
fn a_setting_draws_the_pinned_page_again_at_the_size_the_reader_put_it_to() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    let _media = TextPagePutBack::put();
    stand_pin(Some(PinnedPreview::for_test()));

    let folder = std::env::temp_dir().join("rust-hover-preview-text-selection");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("a-page-under-a-setting.txt");
    std::fs::write(
        &path,
        (0..40).map(|n| format!("line {n}\n")).collect::<String>(),
    )
    .expect("a written page");

    // Page at reader size 200 (`assert_ne` against `current_text_options().font_scale_percent`).
    let reader_size = 200;
    let options = TextPreviewOptions {
        font_scale_percent: reader_size,
        ..current_text_options()
    };
    assert_ne!(
        current_text_options().font_scale_percent,
        reader_size,
        "the configuration's own size has to be another one for this to say anything"
    );
    let Some(page) = load_text_preview(&path, 240, 120, 96, TEST_SCREEN_HEIGHT, options) else {
        panic!("a page of text was not loaded")
    };
    let sized_line = page
        .text_state
        .as_ref()
        .expect("a pinned page keeps state")
        .lines[0]
        .height;
    let drawn_with = options.theme;
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }

    let page_of = || {
        CURRENT_MEDIA.lock().ok().and_then(|slot| {
            slot.as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| (state.options, state.lines[0].height))
        })
    };
    assert_eq!(
        page_of().map(|(options, _)| options.theme),
        Some(drawn_with),
        "the page on screen is drawn in the theme it was loaded with"
    );

    // Theme switched in `CONFIG` (opposite of the loaded theme), then
    // `redraw_pinned_page(hwnd, None)`.
    let wanted = match drawn_with {
        TextTheme::Light => TextTheme::Dark,
        _ => TextTheme::Light,
    };
    let _theme = ThemeSetting::stood_at(wanted);
    let hwnd = HWND(0x1000 as *mut _);
    unsafe { redraw_pinned_page(hwnd, None) };
    assert_eq!(
        page_of().map(|(options, _)| options.theme),
        Some(wanted),
        "a theme the configuration now names is a page painted again in it"
    );
    assert_eq!(
        page_of().map(|(options, _)| options.font_scale_percent),
        Some(reader_size),
        "and the size the reader put it to is the page's own, so it is kept"
    );
    assert_eq!(
        page_of().map(|(_, line)| line),
        Some(sized_line),
        "which is the reader's own letters, not the configuration's"
    );

    // Tray `Text -> Font Size` pick: `redraw_pinned_page(hwnd, Some(150))` overrides the page's
    // font scale and re-renders (line height shrinks).
    unsafe { redraw_pinned_page(hwnd, Some(150)) };
    assert_eq!(
        page_of().map(|(options, _)| options.font_scale_percent),
        Some(150),
        "the size the row names is the page's new size"
    );
    assert!(
        page_of().is_some_and(|(_, line)| line < sized_line),
        "and the page is drawn at it rather than only saying so"
    );

    // Pin taken down (hover only): `redraw_pinned_page` returns early on the `!pinned()` guard, so
    // the page stays at 150.
    stand_pin(None);
    unsafe { redraw_pinned_page(hwnd, Some(300)) };
    assert_eq!(
        page_of().map(|(options, _)| options.font_scale_percent),
        Some(150),
        "a page with no pin over it is left as the hover drew it"
    );
}

/// `load_archive_preview` branches on `pinned()`: hover -> capped painted tree card
/// (`archive_preview::render`, no `text_state`); pinned -> uncapped `archive_preview::listing_text`
/// rendered as a full-mode text page (`text_state`, `current_text_options()`), so the listing is
/// selectable, copyable (`text_preview_clipboard_text` -> `text_of`) and searchable
/// (`text_preview::find_all`). `media_type` stays the caller's (`Archive`).
/// XREF: `src/ui/preview_window/load.rs::load_archive_preview`,
/// `src/text/archive_preview.rs::listing_text`.
#[test]
fn a_pinned_archive_is_a_page_of_text() {
    use std::io::Write as _;

    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();

    let folder = std::env::temp_dir().join("rust-hover-preview-archive-page");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("sample.zip");
    {
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        let mut writer = zip::ZipWriter::new(std::fs::File::create(&path).expect("a zip"));
        writer
            .start_file("docs/report.txt", options)
            .expect("a member");
        writer.write_all(b"x").expect("bytes");
        writer.start_file("readme.txt", options).expect("a member");
        writer.write_all(b"yy").expect("bytes");
        writer.finish().expect("a finished zip");
    }

    // No pin standing: hover load -> `archive_preview::render` tree card, no `text_state`.
    stand_pin(None);
    let cancel = AtomicBool::new(false);
    let hover = load_archive_preview(
        &path,
        400,
        300,
        96,
        TEST_SCREEN_HEIGHT,
        current_archive_options(),
        MediaType::Archive,
        &cancel,
    )
    .expect("a hover's archive card");
    assert_eq!(
        hover.media_type,
        MediaType::Archive,
        "the hover's card is an archive's"
    );
    assert!(
        hover.text_state.is_none(),
        "and a hover has no page to select in"
    );

    // Pin standing: same load returns the listing rendered as a full-mode text page
    // (`text_state` Some).
    stand_pin(Some(PinnedPreview::for_test()));
    let pinned_page = load_archive_preview(
        &path,
        400,
        300,
        96,
        TEST_SCREEN_HEIGHT,
        current_archive_options(),
        MediaType::Archive,
        &cancel,
    )
    .expect("a pinned archive page");

    let (kind, options, scrollable, painted) = {
        let state = pinned_page
            .text_state
            .as_ref()
            .expect("a pinned archive keeps a page's state");
        let painted: Vec<String> = state
            .lines
            .iter()
            .map(|line| {
                line.runs
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>()
            })
            .collect();
        (
            pinned_page.media_type,
            state.options,
            state.scrollable_lines,
            painted,
        )
    };

    // Install into `CURRENT_MEDIA`: clipboard copy and `find_all` read the registered listing text
    // through the page's own `state.options`/`path`.
    let was = CURRENT_MEDIA.lock().ok().and_then(|mut media| media.take());
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(pinned_page);
    }
    let copied = text_preview_clipboard_text();
    let found = text_preview::find_all(&path, options, "report", false, false);
    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = was;
    }

    assert_eq!(kind, MediaType::Archive, "the kind is still the archive's");
    assert_eq!(
        scrollable, 5,
        "the page holds the header, the blank line under it, and every row of the listing"
    );
    assert!(
        painted
            .first()
            .is_some_and(|line| line.contains("sample.zip")),
        "painted from the listing's header: {painted:?}"
    );
    assert!(
        painted.iter().any(|line| line.contains("report.txt")),
        "and its rows are on the page: {painted:?}"
    );
    if crate::text::archive_preview::icon_face().is_some() {
        assert!(
            painted.iter().any(|line| line.contains('\u{E8B7}')),
            "with the folder glyph standing on its row, as the hover draws it: {painted:?}"
        );
    }
    let copied = copied.expect("a copy out of a pinned archive");
    assert!(
        copied.contains("sample.zip") && copied.contains("report.txt"),
        "a copy with nothing selected is the whole listing: {copied:?}"
    );
    assert_eq!(
        found.len(),
        1,
        "and the find bar's search reads the listing as a document"
    );
}
