//! Find-bar state-machine tests over a pinned text page: what the bar holds, what a key or press
//! asks of it, and where its query is found; no pixels are drawn here.
//!
//! The card's geometry and pixels are tested by the chrome (`src/text/pin_chrome/tests/find_bar.rs`).
//! XREF: `src/ui/preview_window/text_find.rs::settle`, `src/ui/preview_window/text_find_field.rs::Field`,
//! `src/text/pin_chrome/find_bar.rs::find_bar_layout`.

use super::text_selection::{a_page_of, PinPutBack};
use super::*;
// `VK_T` is a film's subtitle-step key in `PIN_KEY_COMMANDS` (`src/app/seam.rs`) that the keyboard
// hook swallowed before it stood down for a text field; `VK_TAB` is swallowed with no edit.
use windows::Win32::UI::Input::KeyboardAndMouse::{VK_T, VK_TAB};

/// Write a test text page into the process-global `CURRENT_MEDIA` slot. No `TextPagePutBack` guard
/// here: tests serialize through `the_room_to_itself` and overwrite the slot (`PinPutBack` restores
/// only the pin slot).
fn put_page(text: &str, name: &str, width: u32, height: u32) {
    let Some(page) = a_page_of(text, name, width, height) else {
        panic!("a page of text was not loaded")
    };

    if let Ok(mut slot) = CURRENT_MEDIA.lock() {
        *slot = Some(page);
    }
}

/// Placeholder `HWND` (0x1000) for roads that take one: not a real window, so paint roads bail on
/// `GetWindowRect`; tests read bar/page state, not pixels.
fn a_pin_window() -> HWND {
    HWND(0x1000 as *mut _)
}

/// `(open, query, matches.len(), current, case_sensitive, whole_word)` from `FindState`; panics when
/// there is no text page (`expect`).
fn bar_now() -> (bool, String, usize, Option<usize>, bool, bool) {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| {
                    (
                        state.find.open,
                        state.find.field.text().to_string(),
                        state.find.matches.len(),
                        state.find.current,
                        state.find.case_sensitive,
                        state.find.whole_word,
                    )
                })
        })
        .expect("a pinned page keeps a find bar")
}

/// Document line at the top of the page (`TextPreviewState::first_line`).
fn first_line_now() -> usize {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.first_line)
        })
        .expect("a pinned page keeps its place")
}

/// Query `(caret, anchor)` UTF-8 byte offsets (`src/ui/preview_window/text_find_field.rs::Field`);
/// equal means no selection.
fn caret_now() -> (usize, usize) {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| (state.find.field.caret(), state.find.field.anchor()))
        })
        .expect("a pinned page keeps a find bar")
}

/// Clear `FindState::pending` so the next helper asserts only on the key it queued.
fn clear_the_queue() {
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(find) = media
            .as_mut()
            .and_then(|media| media.text_state.as_mut())
            .map(|state| &mut state.find)
        {
            find.pending.clear();
        }
    }
}

/// Queue one `FindEdit::Typed` per char and call `text_find::settle` after each, as one tick per
/// keystroke would.
fn type_into_the_bar(text: &str) {
    for character in text.chars() {
        text_find::note(FindEdit::Typed(character));
        unsafe { text_find::settle(a_pin_window()) };
    }
}

/// Forty-line page with `needle` on lines 5 and 19 (14 apart) in a 240x60 box: a match can sit
/// outside the visible box.
fn a_page_with_two_needles(name: &str) {
    let text: String = (0..40)
        .map(|n| {
            format!(
                "line {n}{}\n",
                if n == 5 || n == 19 {
                    " needle here"
                } else {
                    ""
                }
            )
        })
        .collect();

    put_page(&text, name, 240, 60);
}

/// Opening leaves an empty query with zero matches and `current == None`; each typed character
/// re-searches on its own `settle`; a query found nowhere drops `current` to `None`; a backspace
/// re-searches like any other edit (`src/ui/preview_window/text_find.rs::settle`).
#[test]
fn a_query_is_typed_into_the_bar_and_every_keystroke_finds_it() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    put_page(
        "needle here\nnothing\nneedle again\n",
        "a-bar-typed-into.txt",
        240,
        80,
    );

    text_find::open_text_find();
    unsafe { text_find::settle(a_pin_window()) };

    let (open, query, count, current, ..) = bar_now();
    assert!(open, "the bar is up");
    assert_eq!(query, "", "and it opens with nothing to look for");
    assert_eq!(
        (count, current),
        (0, None),
        "an empty query holds no match and no current one"
    );

    type_into_the_bar("need");
    let (_, query, count, current, ..) = bar_now();
    assert_eq!(query, "need");
    assert_eq!(count, 2, "both needles are found, one at a time");
    assert_eq!(
        current,
        Some(0),
        "and the reader is put on the first match at or after their line"
    );

    type_into_the_bar("lx");
    let (_, query, count, current, ..) = bar_now();
    assert_eq!(query, "needlx");
    assert_eq!(
        (count, current),
        (0, None),
        "a query found nowhere has no current match"
    );

    text_find::note(FindEdit::Backspace);
    text_find::note(FindEdit::Backspace);
    unsafe { text_find::settle(a_pin_window()) };
    let (_, query, count, ..) = bar_now();
    assert_eq!(query, "need");
    assert_eq!(
        count, 2,
        "a backspace puts back the query the document holds"
    );
}

/// A search sets `current` to the first match at or after `TextPreviewState::first_line` (falling back
/// to index 0 when no match is at or after it); `Step(±1)` moves it and `stepped` wraps modulo total at both
/// ends. `SearchAgain` re-runs the kept query from the reader's `first_line`.
#[test]
fn a_query_starts_at_the_line_the_reader_is_on_and_a_step_wraps() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-started-at.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    let (_, _, count, current, ..) = bar_now();
    assert_eq!(
        (count, current),
        (2, Some(0)),
        "the top of the page is the first needle"
    );

    // Step(1): 0 -> 1; Step(1) again: 1 -> 0 (wraps at the end); Step(-1): 0 -> 1 (wraps back).
    text_find::note(FindEdit::Step(1));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(bar_now().3, Some(1), "a step on takes the next match");

    text_find::note(FindEdit::Step(1));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now().3,
        Some(0),
        "and from the last one it wraps to the first"
    );

    text_find::note(FindEdit::Step(-1));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(bar_now().3, Some(1), "a step back wraps the other way");

    // With `first_line` = 10, `SearchAgain` puts `current` on the line-19 needle (index 1), not the
    // line-5 one (index 0): the first match at or after the top line.
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.first_line = 10;
        }
    }
    text_find::note(FindEdit::SearchAgain);
    unsafe { text_find::settle(a_pin_window()) };

    let (_, _, count, current, ..) = bar_now();
    assert_eq!(count, 2, "the query still finds both needles");
    assert_eq!(
        current,
        Some(1),
        "and the current one is the first at or after the line the reader is on"
    );
}

/// `Close` clears `matches`/`current` (highlights gone) and keeps the query and page position;
/// reopening (`open_text_find`) queues `SearchAgain` for the kept query from `first_line`.
/// XREF: `src/ui/preview_window/media_types.rs::FindState`,
/// `src/ui/preview_window/text_find.rs::open_text_find`.
#[test]
fn a_close_puts_the_highlights_away_and_leaves_the_page_where_it_is() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-closed.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");
    text_find::note(FindEdit::Step(1));
    unsafe { text_find::settle(a_pin_window()) };

    let scrolled_to = first_line_now();
    assert!(
        scrolled_to > 0,
        "the second needle is outside the box, so the page was taken to it"
    );

    text_find::note(FindEdit::Close);
    unsafe { text_find::settle(a_pin_window()) };

    let (open, query, count, current, ..) = bar_now();
    assert!(!open, "the bar is away");
    assert_eq!(query, "needle", "and it keeps the query it was closed with");
    assert_eq!(
        (count, current),
        (0, None),
        "while the places it found are not drawn by anything any more"
    );
    assert_eq!(
        first_line_now(),
        scrolled_to,
        "a close is the bar going, not the page moving back"
    );

    text_find::open_text_find();
    unsafe { text_find::settle(a_pin_window()) };
    let (open, query, count, current, ..) = bar_now();
    assert!(open, "and opening it again is the bar back at that query");
    assert_eq!(query, "needle");
    assert_eq!(
        (count, current),
        (2, Some(1)),
        "with the query found again and the reader on the match at their line"
    );
}

/// `ToggleCase`/`ToggleWholeWord` flip `case_sensitive`/`whole_word` (both default false) and set
/// `settled.search`; whole-word hits follow `src/text/text_preview/document.rs::find_all`'s rule.
#[test]
fn the_two_switches_search_again_under_their_own_answer() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    put_page("Cat cat CAT\nscat cat\n", "a-bar-two-switches.txt", 240, 80);

    text_find::open_text_find();
    type_into_the_bar("cat");

    let (_, _, count, _, case_sensitive, whole_word) = bar_now();
    assert_eq!(
        (case_sensitive, whole_word),
        (false, false),
        "both switches are off"
    );
    assert_eq!(
        count, 5,
        "every case of the letters is found, the one inside `scat` too"
    );

    text_find::note(FindEdit::ToggleCase);
    unsafe { text_find::settle(a_pin_window()) };
    let (_, _, count, _, case_sensitive, _) = bar_now();
    assert!(case_sensitive, "the first switch is on");
    assert_eq!(
        count, 3,
        "and only the lower-case occurrences are left, the one inside `scat` among them"
    );

    text_find::note(FindEdit::ToggleCase);
    text_find::note(FindEdit::ToggleWholeWord);
    unsafe { text_find::settle(a_pin_window()) };
    let (_, _, count, _, case_sensitive, whole_word) = bar_now();
    assert_eq!(
        (case_sensitive, whole_word),
        (false, true),
        "case is back off and whole word on"
    );
    assert_eq!(
        count, 4,
        "every `cat` that stands as a word, and not the one inside `scat`"
    );
}

/// The bar owns every key while open: the hook stands down (`PIN_FIND_BAR_UP`, so keys reach the pin
/// window's `WM_KEYDOWN` arm in `src/ui/preview_window/window_proc.rs` -> `text_find::key_edit_with`)
/// and that arm queues at most one edit and returns 0. Under a query `←`/`→` move the query caret
/// (not the folder walk), `Enter` steps matches with the caret unmoved, and `PgUp`/`PgDn`, `Space`,
/// `T` and `Tab` queue no edit and no `PinCommand`; bar closed, `→` is `PinCommand::Next` again.
#[test]
fn the_bars_keys_are_not_the_pins_while_it_is_up() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-inert-keys.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    // One `WM_KEYDOWN` through `window_proc` (bar-open arm -> `key_edit` -> `note`, returns 0), then
    // `settle`; returns the `PinCommand` queued (`None` while the bar swallows the key).
    let press = |vk: u16| {
        take_pin_command();
        unsafe { window_proc(a_pin_window(), WM_KEYDOWN, WPARAM(vk as usize), LPARAM(0)) };
        unsafe { text_find::settle(a_pin_window()) };
        take_pin_command()
    };

    assert_eq!(caret_now(), (6, 6), "the caret is after the query typed");

    assert_eq!(
        press(VK_LEFT.0),
        None,
        "the left arrow walks no folder under a query"
    );
    assert_eq!(caret_now(), (5, 5), "it moves the caret inside the query");
    assert_eq!(press(VK_RIGHT.0), None);
    assert_eq!(caret_now(), (6, 6), "and the right arrow moves it back");

    // `Enter` maps to `Step(1)` (0 -> 1) and leaves `(caret, anchor)` unchanged; `PgUp`/`PgDn` map to no
    // edit (`text_find::key_edit_with`), so `current` stays 1.
    let (caret, anchor) = caret_now();
    assert_eq!(press(VK_RETURN.0), None);
    assert_eq!(bar_now().3, Some(1), "`Enter` steps to the next match");
    assert_eq!((caret, anchor), caret_now(), "and the caret did not move");
    assert_eq!(press(VK_PRIOR.0), None);
    assert_eq!(bar_now().3, Some(1), "and `PgUp` is nothing under a query");
    assert_eq!(press(VK_NEXT.0), None);
    assert_eq!(bar_now().3, Some(1), "and neither is `PgDn`");

    // Snapshot (query, count, current, first_line) after `Enter`'s step; `Space`, `T` and `Tab` below
    // must leave all four unchanged.
    let (_, query, count, current, ..) = bar_now();
    let standing = (query, count, current, first_line_now());

    // `Space` (also the pin's toggle key), `T` (subtitle step) and `Tab` land as no edit and no
    // `PinCommand`; their characters would arrive only from a separate `WM_CHAR` (next test).
    for vk in [VK_SPACE.0, VK_T.0, VK_TAB.0] {
        assert_eq!(press(vk), None, "{vk:#06x} is nobody's key under a query");
    }
    let (_, query, count, current, ..) = bar_now();
    assert_eq!(
        (query, count, current, first_line_now()),
        standing,
        "and nothing the page answers moved under the query: not its place, not its matches"
    );

    // Bar closed (`text_find::is_open` false): the same `→` arm queues `PinCommand::Next`.
    text_find::note(FindEdit::Close);
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        press(VK_RIGHT.0),
        Some(PinCommand::Next),
        "with the bar away the right arrow is the pin's walk again"
    );
}

/// Caret/selection keys through the bar's only key table: `key_edit_with(vk, held)` -> `FindEdit::Move`
/// -> `note` -> `settle` (`src/ui/preview_window/text_find.rs`). `Shift` extends from the anchor,
/// `Ctrl` moves by a word (`Motion::WordLeft`/`WordRight`), `Enter`/`Shift`+`Enter` step matches and
/// leave the caret alone; a page key maps to no edit (`the_bars_keys_are_not_the_pins_while_it_is_up`).
#[test]
fn the_caret_keys_move_the_caret_under_a_query() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-caret-keys.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    let (_, query, count, ..) = bar_now();
    assert_eq!(caret_now(), (6, 6), "the caret is after the query typed");

    let plain = text_find::Modifiers::default();
    let shift = text_find::Modifiers {
        shift: true,
        control: false,
    };
    let control = text_find::Modifiers {
        shift: false,
        control: true,
    };
    let press = |vk: u16, held| {
        let edit =
            text_find::key_edit_with(vk as i32, held).expect("a key the field's one table answers");
        text_find::note(edit);
        unsafe { text_find::settle(a_pin_window()) };
    };

    // `←`/`→` move the caret one character either way.
    press(VK_LEFT.0, plain);
    assert_eq!(
        caret_now(),
        (5, 5),
        "`←` moves the caret one character back"
    );
    press(VK_RIGHT.0, plain);
    assert_eq!(caret_now(), (6, 6), "`→` moves it forward again");

    // `Home`/`End` go to byte 0 / byte len (6).
    press(VK_HOME.0, plain);
    assert_eq!(caret_now(), (0, 0), "`Home` puts the caret at the start");
    press(VK_END.0, plain);
    assert_eq!(caret_now(), (6, 6), "`End` puts it at the end");

    // `Shift`+`←` extends (`caret` 6 -> 5, `anchor` stays 6) and leaves the query text alone.
    press(VK_LEFT.0, shift);
    assert_eq!(
        caret_now(),
        (5, 6),
        "`Shift`+`←` grows the selection back from the caret"
    );
    assert_eq!(bar_now().1, query, "and the query's text is left alone");

    // `Ctrl`+`←`/`→` move by word (`WordLeft`: 5 -> 0, `WordRight`: 0 -> 6 on `needle`).
    press(VK_LEFT.0, control);
    assert_eq!(
        caret_now(),
        (0, 0),
        "`Ctrl`+`←` goes to the start of the word"
    );
    press(VK_RIGHT.0, control);
    assert_eq!(caret_now(), (6, 6), "`Ctrl`+`→` goes to the end of it");

    // `Enter` -> `Step(1)` (0 -> 1), `Shift`+`Enter` -> `Step(-1)` (1 -> 0);
    // `(caret, anchor)` and count unchanged.
    let (caret, anchor) = caret_now();
    press(VK_RETURN.0, plain);
    assert_eq!(bar_now().3, Some(1), "the next match is the reader's");
    assert_eq!((caret, anchor), caret_now(), "and the caret did not move");
    assert_eq!(bar_now().2, count, "over the places the same query found");
    press(VK_RETURN.0, shift);
    assert_eq!(bar_now().3, Some(0), "and `Shift`+`Enter` steps them back");
    assert_eq!(
        (caret, anchor),
        caret_now(),
        "with the caret still where it was"
    );
}

/// A searched batch always paints: `settle`'s gate is `!settled.search && as_drawn() == before`. An
/// opened bar whose kept query matches nothing has the same `Drawn` before and after the search
/// (`0/0`, `current = None`), so the gate would skip the paint and leave the card invisible until an
/// unrelated repaint. Test: `SearchAgain` on a zero-match query adds exactly 1 to `BAR_PAINTS`.
#[test]
fn a_search_that_finds_nothing_still_asks_for_the_paint() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-searched-nothing.txt");

    text_find::open_text_find();
    type_into_the_bar("a word the page does not hold");
    assert_eq!(bar_now().2, 0, "the page holds no such word");

    let paints = || text_find::BAR_PAINTS.load(Ordering::Relaxed);
    let before = paints();
    text_find::note(FindEdit::SearchAgain);
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        paints(),
        before + 1,
        "a search that found nothing draws the bar it was asked of"
    );
}

/// A queued edit that leaves `Drawn` unchanged draws nothing: `Home`/`←`/`Shift`+`Home` at offset 0
/// are still queued `Move`s, but `settle` returns before `BAR_PAINTS` when
/// `!settled.search && as_drawn() == before` (a band repaint copies the whole page frame under the card).
#[test]
fn a_key_that_moved_nothing_asks_for_no_repaint() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-no-op-key.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    let paints = || text_find::BAR_PAINTS.load(Ordering::Relaxed);
    let plain = text_find::Modifiers::default();
    let press = |vk: u16, held| {
        let edit =
            text_find::key_edit_with(vk as i32, held).expect("a key the field's one table answers");
        text_find::note(edit);
        unsafe { text_find::settle(a_pin_window()) };
    };

    // `Home` from caret 6 moves it to 0: `Drawn` changes, so `settle` adds 1 to `BAR_PAINTS`.
    let before = paints();
    press(VK_HOME.0, plain);
    assert_eq!(
        caret_now(),
        (0, 0),
        "the caret is at the start of the query"
    );
    assert_eq!(
        paints(),
        before + 1,
        "a move that moved asked for the band again"
    );

    // `Home` again, `←` at offset 0, and `Shift`+`Home` with anchor already 0: three queued `Move`s that
    // leave `(caret, anchor)` unchanged, so no paint.
    let shift = text_find::Modifiers {
        shift: true,
        control: false,
    };
    for (vk, held, name) in [
        (VK_HOME.0, plain, "Home"),
        (VK_LEFT.0, plain, "←"),
        (VK_HOME.0, shift, "Shift+Home"),
    ] {
        press(vk, held);
        assert_eq!(caret_now(), (0, 0), "{name} moved nothing");
        assert_eq!(
            paints(),
            before + 1,
            "{name} at the start of the query repainted nothing"
        );
    }

    // `→` moves caret 0 -> 1: `BAR_PAINTS` increments, so the gate is the state change, not the queue.
    press(VK_RIGHT.0, plain);
    assert_eq!(caret_now(), (1, 1));
    assert_eq!(paints(), before + 2, "a move that moved is drawn");
}

/// The repaint gate compares `Drawn` (open, query, caret, anchor, switches, count, current), never the
/// rendered scroll: `query_run` derives the origin from the caret on every paint and stores nothing,
/// and two different carets can share one origin. On a too-wide query `Home` off the end (caret ->
/// 0) paints once, a second `Home` does not, and `End` (caret -> len) paints again.
/// XREF: `src/ui/preview_window/text_find.rs::Drawn`, `src/text/pin_chrome/find_bar.rs::query_run`.
#[test]
fn a_caret_move_that_scrolls_a_long_query_is_drawn_and_one_that_moved_nothing_is_not() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-scrolled-query.txt");

    text_find::open_text_find();
    type_into_the_bar(
        "a query too long for the card's own field, so that its own beginning is cut away",
    );

    let paints = || text_find::BAR_PAINTS.load(Ordering::Relaxed);
    let plain = text_find::Modifiers::default();
    let press = |vk: u16| {
        let edit = text_find::key_edit_with(vk as i32, plain)
            .expect("a key the field's one table answers");
        text_find::note(edit);
        unsafe { text_find::settle(a_pin_window()) };
    };

    // `Home` moves caret len -> 0: `query_run` shifts the origin so the run's start shows, `Drawn`
    // changed -> one paint.
    let before = paints();
    press(VK_HOME.0);
    assert_eq!(
        caret_now(),
        (0, 0),
        "the caret is at the start of the query"
    );
    assert_eq!(
        paints(),
        before + 1,
        "a move that scrolled the run to its beginning is drawn"
    );

    // Second `Home`: `Drawn` equals `before`, so `settle` returns before `BAR_PAINTS`.
    press(VK_HOME.0);
    assert_eq!(
        paints(),
        before + 1,
        "Home at the start of a long query repainted nothing"
    );

    // `End` moves caret 0 -> len: the run scrolls back to its end and `Drawn` changes again.
    press(VK_END.0);
    assert_eq!(
        caret_now().0,
        bar_now().1.len(),
        "the caret is back at the end"
    );
    assert_eq!(
        paints(),
        before + 2,
        "a move that scrolled the run back is drawn"
    );
}

/// One key on the pin's single road while the bar is open: `key_edit_with(vk, held)` is queued as a
/// key edit, a typing key arrives only as `FindEdit::Typed(char)` from the following `WM_CHAR` (the
/// hook passes the key-down on so `TranslateMessage` makes it), and both roads must never fire for
/// one key (double type). Returns the one queued edit, or `None` for a key the bar only swallows.
/// XREF: `src/ui/preview_window/window_proc.rs::window_proc`,
/// `src/ui/preview_window/text_find.rs::key_edit_with`.
fn the_window_is_handed(
    vk: u16,
    held: text_find::Modifiers,
    typed: Option<char>,
) -> Option<FindEdit> {
    clear_the_queue();

    let key = text_find::key_edit_with(vk as i32, held);
    if let Some(edit) = key {
        text_find::note(edit);
    }

    // A typing key answers nothing in `key_edit_with`; its character is the `WM_CHAR` road, and a
    // key-down that also queued an edit would type it twice.
    assert!(
        typed.is_none() || key.is_none(),
        "{vk:#06x} types a character and must not also be a key the field answers"
    );
    if let Some(character) = typed {
        text_find::note(FindEdit::Typed(character));
    }

    let queued: Vec<FindEdit> = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.find.pending.clone())
        })
        .unwrap_or_default();
    assert!(
        queued.len() <= 1,
        "{vk:#06x} under {held:?} asked the bar for {queued:?}"
    );
    queued.first().copied()
}

/// Table test of the road a focused pin gives the bar: each row is `(vk, Modifiers, char typed by
/// TranslateMessage or None, expected queued FindEdit or None)`. A key lost between keyboard and
/// field — as `Space`/`T` were while the hook swallowed them — fails its row; a key added to
/// `PIN_KEY_COMMANDS` without the hook's field gate fails
/// `src/shell/key_input.rs::a_find_bar_that_is_up_passes_on_every_key_the_pin_answers`.
#[test]
fn every_key_the_field_needs_reaches_it_by_the_road_a_pin_gives_it() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-every-key.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    let plain = text_find::Modifiers::default();
    let shift = text_find::Modifiers {
        shift: true,
        control: false,
    };
    let control = text_find::Modifiers {
        shift: false,
        control: true,
    };
    let both = text_find::Modifiers {
        shift: true,
        control: true,
    };
    let left = text_find_field::Motion::CharacterLeft;
    let right = text_find_field::Motion::CharacterRight;
    let word_left = text_find_field::Motion::WordLeft;
    let word_right = text_find_field::Motion::WordRight;
    let home = text_find_field::Motion::Home;
    let end = text_find_field::Motion::End;

    // (vk, modifiers, char typed via WM_CHAR or None, expected queued FindEdit or None).
    let rows: &[(u16, text_find::Modifiers, Option<char>, Option<FindEdit>)] = &[
        // Caret keys: arrows and Home/End, plain / Shift (extend) / Ctrl (word move).
        (VK_LEFT.0, plain, None, Some(FindEdit::Move(left, false))),
        (VK_LEFT.0, shift, None, Some(FindEdit::Move(left, true))),
        (
            VK_LEFT.0,
            control,
            None,
            Some(FindEdit::Move(word_left, false)),
        ),
        (VK_LEFT.0, both, None, Some(FindEdit::Move(word_left, true))),
        (VK_RIGHT.0, plain, None, Some(FindEdit::Move(right, false))),
        (VK_RIGHT.0, shift, None, Some(FindEdit::Move(right, true))),
        (
            VK_RIGHT.0,
            control,
            None,
            Some(FindEdit::Move(word_right, false)),
        ),
        (VK_HOME.0, plain, None, Some(FindEdit::Move(home, false))),
        (VK_HOME.0, shift, None, Some(FindEdit::Move(home, true))),
        (VK_HOME.0, control, None, Some(FindEdit::Move(home, false))),
        (VK_END.0, plain, None, Some(FindEdit::Move(end, false))),
        (VK_END.0, shift, None, Some(FindEdit::Move(end, true))),
        // Matches: Enter and F3 -> Step(1); Shift makes either Step(-1).
        (VK_F3.0, plain, None, Some(FindEdit::Step(1))),
        (VK_F3.0, shift, None, Some(FindEdit::Step(-1))),
        (VK_RETURN.0, plain, None, Some(FindEdit::Step(1))),
        (VK_RETURN.0, shift, None, Some(FindEdit::Step(-1))),
        // Up/Down are the run's query history (`History(-1)`/`History(1)`), matched before the Ctrl arm, so
        // Ctrl+Down is still `History(1)`; PgUp/PgDn map to no edit at all.
        (VK_UP.0, plain, None, Some(FindEdit::History(-1))),
        (VK_DOWN.0, plain, None, Some(FindEdit::History(1))),
        (VK_DOWN.0, control, None, Some(FindEdit::History(1))),
        (VK_PRIOR.0, plain, None, None),
        (VK_NEXT.0, plain, None, None),
        (VK_ESCAPE.0, plain, None, Some(FindEdit::ClearOrClose)),
        // Field keys: Backspace/Delete (Ctrl: word delete), Ctrl+A/C/X/V, Ctrl+Z undo,
        // Ctrl+Y and Ctrl+Shift+Z redo.
        (VK_BACK.0, plain, None, Some(FindEdit::Backspace)),
        (VK_BACK.0, control, None, Some(FindEdit::DeleteWordLeft)),
        (VK_DELETE.0, plain, None, Some(FindEdit::DeleteForward)),
        (VK_DELETE.0, control, None, Some(FindEdit::DeleteWordRight)),
        (VK_A.0, control, None, Some(FindEdit::SelectAll)),
        (VK_C.0, control, None, Some(FindEdit::Copy)),
        (VK_X.0, control, None, Some(FindEdit::Cut)),
        (VK_V.0, control, None, Some(FindEdit::Paste)),
        (VK_Z.0, control, None, Some(FindEdit::Undo)),
        (VK_Z.0, both, None, Some(FindEdit::Redo)),
        (VK_Y.0, control, None, Some(FindEdit::Redo)),
        // Characters arrive only as `WM_CHAR` (`Typed`), never as a key edit: `a`, `Space` and both cases of
        // `T` (`Space`/`T` are the pair a query lost while the hook swallowed their key-downs).
        (b'a' as u16, plain, Some('a'), Some(FindEdit::Typed('a'))),
        (VK_SPACE.0, plain, Some(' '), Some(FindEdit::Typed(' '))),
        (VK_T.0, plain, Some('t'), Some(FindEdit::Typed('t'))),
        (VK_T.0, shift, Some('T'), Some(FindEdit::Typed('T'))),
        // `Tab`: swallowed with no edit (the query field has no tab stop).
        (VK_TAB.0, plain, None, None),
    ];

    for (vk, held, typed, lands) in rows {
        assert_eq!(
            the_window_is_handed(*vk, *held, *typed),
            *lands,
            "{vk:#06x} under {held:?} must reach the field as {lands:?}"
        );
    }

    // The query really holds them: `window_proc` gets the key-down (returns 0, queues no key edit for
    // `Space`/`T`) followed by the `WM_CHAR` `TranslateMessage` makes of a key the hook passed on.
    clear_the_queue();
    unsafe { text_find::settle(a_pin_window()) };
    let query_was = bar_now().1;
    assert_eq!(query_was, "needle");
    for (vk, character) in [(VK_SPACE.0, ' '), (VK_T.0, 't'), (VK_T.0, 'T')] {
        let answered =
            unsafe { window_proc(a_pin_window(), WM_KEYDOWN, WPARAM(vk as usize), LPARAM(0)) };
        assert_eq!(
            answered.0, 0,
            "{vk:#06x} is the bar's, and the bar swallows it after the field has read it"
        );
        unsafe {
            window_proc(
                a_pin_window(),
                WM_CHAR,
                WPARAM(character as usize),
                LPARAM(0),
            )
        };
    }
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now().1,
        format!("{query_was} tT"),
        "a space and both cases of `t` are typed into the query"
    );
}

/// `text_find::typed_character` maps one UTF-16 code unit to `Some(char)` iff it is a BMP scalar that
/// is not a control char; lone surrogates (0xD83D/0xDE00) fail `char::from_u32`, and control units
/// (backspace 8, return 13) are dropped so keys answered in `key_edit_with` are not applied twice.
#[test]
fn a_character_is_typed_only_when_it_is_a_printable_one_of_the_basic_plane() {
    assert_eq!(text_find::typed_character('a' as usize), Some('a'));
    assert_eq!(text_find::typed_character('é' as usize), Some('é'));
    assert_eq!(
        text_find::typed_character(8),
        None,
        "a backspace is a key, not a character"
    );
    assert_eq!(text_find::typed_character(13), None, "and so is a return");
    assert_eq!(
        text_find::typed_character(0xD83D),
        None,
        "a high surrogate is half of a character the bar does not hold"
    );
    assert_eq!(
        text_find::typed_character(0xDE00),
        None,
        "and so is a low one"
    );
}

/// `Find Next` with the bar up queues `FindEdit::Step(1)` and returns before touching the page's
/// selection: the selection stays `(0,0)..(0,4)` while the bar's `current` moves 0 -> 1.
/// XREF: `src/ui/preview_window/text_selection.rs::find_next_in_text_preview`.
#[test]
fn a_find_next_with_the_bar_up_steps_its_query_rather_than_the_selection() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-find-next.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    let selection = text_preview::Selection {
        anchor: (0, 0),
        caret: (0, 4),
    };
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.selection = Some(selection);
        }
    }

    unsafe { find_next_in_text_preview(a_pin_window()) };
    unsafe { text_find::settle(a_pin_window()) };

    assert_eq!(bar_now().3, Some(1), "the bar moved to its next match");
    let still_selected = CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .and_then(|state| state.selection)
    });
    assert_eq!(
        still_selected,
        Some(selection),
        "and the page's own selection did not move with it"
    );
}

/// The bar belongs to the document it was opened on: `keep_text_place` carries only `first_line`,
/// `selection` and `font_scale_percent` to the next page, so its `find` is the default `FindState`
/// (closed, empty query, no matches).
/// XREF: `src/ui/preview_window/pin_install.rs::keep_text_place`,
/// `src/ui/preview_window/media_types.rs::FindState`.
#[test]
fn another_file_does_not_inherit_the_bar_a_page_was_searched_with() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-left-behind.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");
    assert!(
        bar_now().0,
        "the page being walked away from has the bar up"
    );

    let Some(next) = a_page_of("another page\naltogether\n", "a-bar-moved-to.txt", 240, 60) else {
        panic!("a page of text was not loaded")
    };
    let carried = keep_text_place(next);

    let state = carried
        .text_state
        .as_ref()
        .expect("a page of text keeps its state");
    assert!(
        !state.find.open,
        "the next file's page has no bar standing over it"
    );
    assert_eq!(
        state.find.field.text(),
        "",
        "and no query it never searched"
    );
    assert!(
        state.find.matches.is_empty(),
        "and no places in a document it is not showing"
    );
}

/// `press` hit-tests the same `FindBar` (`text_find::find_bar` ->
/// `src/text/pin_chrome/find_bar.rs::FindBar::part_at`) that paint draws: `case`/`whole_word` toggle
/// and re-search (5 -> 3 -> 5 -> 4 matches), `next`/`previous` step `current` 0 -> 1 -> 0, the cross
/// closes the bar and `find_bar()` becomes `None`. A press in `card.query` is the card's (routes to
/// `press_the_field`, `bar_now()` unchanged); a press left of `card.panel` returns `false` (the page's).
#[test]
fn a_press_on_the_card_answers_its_own_controls() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    put_page("Cat cat CAT\nscat cat\n", "a-bar-pressed-on.txt", 240, 80);

    text_find::open_text_find();
    type_into_the_bar("cat");
    assert_eq!(
        bar_now().2,
        5,
        "every case of the letters is found to begin with"
    );

    let card = text_find::find_bar()
        .expect("the card the bar is drawn in")
        .card;
    let middle = |rect: RECT| ((rect.left + rect.right) / 2, (rect.top + rect.bottom) / 2);
    let press = |rect: RECT| {
        let (x, y) = middle(rect);
        text_find::press(x, y)
    };

    assert!(press(card.case), "a press on a switch is the card's");
    unsafe { text_find::settle(a_pin_window()) };
    assert!(bar_now().4, "the case switch is on");
    assert_eq!(bar_now().2, 3, "and the search ran again under it");

    assert!(press(card.case));
    unsafe { text_find::settle(a_pin_window()) };
    assert!(!bar_now().4, "the same press turns it off again");
    assert_eq!(bar_now().2, 5, "and every case is found again");

    assert!(press(card.whole_word));
    unsafe { text_find::settle(a_pin_window()) };
    assert!(bar_now().5, "the whole-word switch is on");
    assert_eq!(
        bar_now().2,
        4,
        "and the one inside `scat` is no longer a word"
    );

    assert!(press(card.next));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(bar_now().3, Some(1), "the arrow on the right steps on");
    assert!(press(card.previous));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(bar_now().3, Some(0), "and the one on the left steps back");

    // (card.query.left + 1, card.query.top + 1) lies inside `card.query`: `press` routes it to
    // `press_the_field` (caret moves, `focused = Field`, `dragging = true`), and `bar_now()` reads
    // neither caret nor focus, so the tuple is unchanged.
    let (x, y) = (card.query.left + 1, card.query.top + 1);
    let before = bar_now();
    assert!(
        text_find::press(x, y),
        "the card's own face is the card's too"
    );
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now(),
        before,
        "and a press there asks nothing of the bar"
    );

    assert!(
        !text_find::press(card.panel.left - 2, card.panel.top + 2),
        "a press beside the card is the page's"
    );

    assert!(press(card.close));
    unsafe { text_find::settle(a_pin_window()) };
    assert!(!bar_now().0, "the cross puts the bar away");
    assert!(
        text_find::find_bar().is_none(),
        "and there is no card left to press"
    );
}

/// Whether a chevron hold is armed (`FindState::hold.is_some()`). `press` -> `take_the_press` arms
/// `Hold` BEFORE queueing the press's own `Step`, so it is true from the press until `release` or the
/// close arms clear it; `step_the_hold` queues further repeats from `due`.
/// XREF: `src/ui/preview_window/media_types.rs::Hold`, `src/ui/preview_window/text_find.rs::take_the_press`.
fn repeating() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| state.find.hold.is_some())
        })
        .unwrap_or(false)
}

/// Forty lines with `needle` on lines 5 and 19 in a 420x140 box: tall enough for the card's single
/// row plus margins and wide enough not to squeeze the query field (`find_bar_layout` returns a
/// zeroed `FindBar` when `height - margin < padding * 2 + row`).
/// XREF: `src/text/pin_chrome/find_bar.rs::find_bar_layout`.
fn a_tall_page_with_two_needles(name: &str) {
    let text: String = (0..40)
        .map(|n| {
            format!(
                "line {n}{}
",
                if n == 5 || n == 19 {
                    " needle here"
                } else {
                    ""
                }
            )
        })
        .collect();

    // Wide enough for the card (FIND_BAR_WIDTH = 380 logical px): on a narrower page `find_bar_layout`
    // shrinks the panel to the right margin and the query field keeps only the pixels the fixed-size
    // switches/count/arrows leave.
    put_page(&text, name, 420, 140);
}

/// Centre of a card box in window coordinates.
fn middle_of(rect: RECT) -> (i32, i32) {
    ((rect.left + rect.right) / 2, (rect.top + rect.bottom) / 2)
}

/// A chevron is hold-to-repeat: `press` queues its own `Step` and arms `Hold` (`due = now +
/// HOLD_DELAY_MS`); `step_the_hold(now)` then queues a `Step` every `HOLD_REPEAT_MS` once due, until
/// `release` (`HOLD_DELAY_MS` 350 ms, `HOLD_REPEAT_MS` 90 ms; `src/ui/preview_window/text_find.rs`).
#[test]
fn a_held_chevron_steps_once_at_the_press_and_then_on_the_ticks_clock() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_tall_page_with_two_needles("a-bar-held.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");
    assert_eq!(
        bar_now().3,
        Some(0),
        "the reader starts on the first of the two needles"
    );

    let card = text_find::find_bar()
        .expect("the card the bar is drawn in")
        .card;
    let pressed = Instant::now();
    let (x, y) = middle_of(card.next);
    assert!(text_find::press(x, y), "a press on the arrow is the card's");
    assert!(repeating(), "and a chevron pressed arms the hold behind it");

    // The press's own `Step(1)` is already queued; the first `settle` applies it while
    // `step_the_hold` sees `due > now`.
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(bar_now().3, Some(1), "the press itself steps once");

    // Before `due` (+350 ms) `step_the_hold` queues nothing: letting go inside the delay leaves the one step.
    text_find::step_the_hold(pressed + Duration::from_millis(text_find::HOLD_DELAY_MS - 1));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now().3,
        Some(1),
        "and the hold steps nothing before its delay"
    );

    // At +370 ms `due` has passed (step to 0); +390 ms is before the next `due` (+440 ms), so no step.
    text_find::step_the_hold(pressed + Duration::from_millis(text_find::HOLD_DELAY_MS + 20));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now().3,
        Some(0),
        "the first repeat comes a delay after the press"
    );

    text_find::step_the_hold(pressed + Duration::from_millis(text_find::HOLD_DELAY_MS + 40));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now().3,
        Some(0),
        "and the next one an interval after that, not on every tick"
    );

    text_find::step_the_hold(
        pressed + Duration::from_millis(text_find::HOLD_DELAY_MS + text_find::HOLD_REPEAT_MS + 20),
    );
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now().3,
        Some(1),
        "one interval further on, one step more"
    );
}

/// `release` clears `pressed`/`dragging`/`hold`, so a later `step_the_hold` queues nothing. `Esc` on a
/// non-empty query clears the query only (hold stays armed); the second `Esc` (empty query) closes the
/// bar and clears `hold` (`text_find::release`, `text_find::step_the_hold`).
#[test]
fn a_release_or_an_escape_stops_a_held_chevron() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_tall_page_with_two_needles("a-bar-let-go-of.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    let card = text_find::find_bar()
        .expect("the card the bar is drawn in")
        .card;
    let pressed = Instant::now();
    let (x, y) = middle_of(card.next);
    assert!(text_find::press(x, y));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(bar_now().3, Some(1), "the press stepped once");

    assert!(text_find::release(), "the card was holding that press");
    assert!(!repeating(), "and the release let the hold go with it");
    text_find::step_the_hold(pressed + Duration::from_millis(text_find::HOLD_DELAY_MS + 400));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now().3,
        Some(1),
        "a chevron that is no longer held steps no further"
    );

    // Only the chevrons arm a hold; Escape is a key on the bar, not a held button.
    assert!(text_find::press(x, y));
    assert!(repeating(), "a press arms the hold again");
    assert_eq!(
        text_find::key_edit(VK_ESCAPE.0 as i32),
        Some(FindEdit::ClearOrClose)
    );
    // First `Esc` empties the query (bar stays open, hold stays armed); the second closes the bar and
    // drops `hold` (`FindEdit::ClearOrClose`).
    text_find::note(FindEdit::ClearOrClose);
    unsafe { text_find::settle(a_pin_window()) };
    assert!(bar_now().0, "Escape on a query with text leaves the bar up");
    assert_eq!(bar_now().1, "", "and empties the query");
    assert!(
        repeating(),
        "while the button the hand is still on goes on stepping"
    );

    text_find::note(FindEdit::ClearOrClose);
    unsafe { text_find::settle(a_pin_window()) };
    assert!(!bar_now().0, "and an Escape on an empty query puts it away");
    assert!(!repeating(), "the hold goes with the bar");
}

/// One-shot controls: `press` on `case`/`whole_word` queues the toggle + re-search, on `close` queues
/// `Close`; `take_the_press` arms `Hold` only for `Previous`/`Next`, so a held switch or cross never
/// steps `current`.
#[test]
fn the_switches_and_the_cross_are_one_shot_and_arm_no_hold() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_tall_page_with_two_needles("a-bar-one-shot.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    let card = text_find::find_bar()
        .expect("the card the bar is drawn in")
        .card;
    let held = Instant::now() + Duration::from_millis(text_find::HOLD_DELAY_MS + 1000);
    let current = bar_now().3;

    for rect in [card.case, card.whole_word] {
        let (x, y) = middle_of(rect);
        assert!(text_find::press(x, y));
        assert!(!repeating(), "a switch pressed arms no hold");
        text_find::step_the_hold(held);
        unsafe { text_find::settle(a_pin_window()) };
        text_find::release();
    }
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        bar_now().3,
        current,
        "neither switch walks the matches however long it was held"
    );

    let (x, y) = middle_of(card.close);
    assert!(text_find::press(x, y));
    assert!(!repeating(), "and the cross arms none either");
    text_find::step_the_hold(held);
    unsafe { text_find::settle(a_pin_window()) };
    assert!(!bar_now().0, "the cross puts the bar away");
}

/// Box change keeps the bar: `relayout_text_for_the_box` re-renders with `state.find.highlights()`
/// (document places), replaces `media.frames[0]` and updates only `screen_height`/`width`/`height`/
/// `first_line`/`visible_lines`/`scrollable_lines`/`scrollbar`/`lines`; `FindState` (open, query,
/// switches, matches, current) is untouched.
/// XREF: `src/ui/preview_window/pointer.rs::relayout_text_for_the_box`,
/// `src/ui/preview_window/media_types.rs::FindState`.
#[test]
fn a_box_change_keeps_the_bar_and_the_places_it_found() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    put_page(
        "needle here\nnothing\nneedle again\n",
        "a-bar-box-changed.txt",
        240,
        80,
    );

    text_find::open_text_find();
    type_into_the_bar("needle");
    let before = bar_now();
    assert_eq!(before.2, 2, "both needles are found in the first box");

    relayout_text_for_the_box((0, 0, 180, 120));

    let after = bar_now();
    assert!(after.0, "the bar is still up over the page");
    assert_eq!(after.1, before.1, "at the query it was typed with");
    assert_eq!(
        (after.2, after.4, after.5),
        (before.2, before.4, before.5),
        "and its places and switches are places in the document, which did not move"
    );
    assert!(
        CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| {
                media
                    .as_ref()
                    .and_then(|media| media.text_state.as_ref())
                    .map(|state| (state.width, state.height, state.find.highlights().is_some()))
            })
            .is_some_and(|(width, height, drawn)| width == 180 && height == 120 && drawn),
        "the page is laid out for the new box and the frame is drawn with the places on it"
    );
}

/// `Esc` (`FindEdit::ClearOrClose`) clears first, closes second: a non-empty query is committed to
/// history and cleared (bar stays open, matches 0, current `None`); an empty query closes the bar
/// (`take_settled` clears `matches`/`current`/`open`).
#[test]
fn escape_empties_the_query_before_it_closes_the_bar() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-escape.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");
    assert_eq!(bar_now().2, 2, "the query is found twice");

    let esc = text_find::key_edit(VK_ESCAPE.0 as i32);
    assert_eq!(
        esc,
        Some(FindEdit::ClearOrClose),
        "Escape is the bar's own key"
    );
    text_find::note(FindEdit::ClearOrClose);
    unsafe { text_find::settle(a_pin_window()) };

    let (open, query, count, current, ..) = bar_now();
    assert!(open, "the bar is still up over the page");
    assert_eq!(query, "", "and the query it was holding is gone");
    assert_eq!(
        (count, current),
        (0, None),
        "with nothing left to highlight"
    );

    text_find::note(FindEdit::ClearOrClose);
    unsafe { text_find::settle(a_pin_window()) };
    assert!(
        !bar_now().0,
        "and Escape on an empty query puts the bar away"
    );
}

/// `Ctrl`+`F` on an already-open bar with no page selection: `open_text_find` takes the `else`
/// `Field::select_all` arm (focus is `Field`, so `the_pages_selection()` is `None`) and queues no
/// `SearchAgain`; the next `Typed` replaces the selected query (`needle` -> `x`).
/// XREF: `src/ui/preview_window/text_find.rs::open_text_find`,
/// `src/ui/preview_window/text_find_field.rs::Field::select_all`.
#[test]
fn a_ctrl_f_over_an_open_bar_selects_the_query_rather_than_appending_to_it() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-found-again.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");

    text_find::open_text_find();
    unsafe { text_find::settle(a_pin_window()) };
    let (selected, text) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| {
                    (
                        state.find.field.selection(),
                        state.find.field.text().to_string(),
                    )
                })
        })
        .expect("a pinned page keeps a find bar");
    assert_eq!(text, "needle", "the query is the one it already held");
    assert_eq!(
        selected,
        Some((0, 6)),
        "and the whole of it is selected for what is typed next"
    );

    text_find::note(FindEdit::Typed('x'));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(bar_now().1, "x", "so the next character replaces it");
}

/// `Ctrl`+`F` over a closed bar with a page selection seeds the query with the selection's first
/// line, replacing the query the bar was left holding (`nothing` -> `needle`), and queues
/// `SearchAgain`; `Field::seed` selects the seeded text (`caret = len`, `anchor = 0`).
/// XREF: `src/ui/preview_window/text_find.rs::open_text_find`,
/// `src/ui/preview_window/text_find_field.rs::Field::seed`.
#[test]
fn a_ctrl_f_over_a_page_with_a_selection_seeds_the_query_with_it() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-seeded.txt");

    // Bar opened, queried with `nothing`, then closed: `Close` keeps the query, so a seed landing as
    // `needle` is distinguishable from the kept query.
    text_find::open_text_find();
    type_into_the_bar("nothing");
    text_find::note(FindEdit::Close);
    unsafe { text_find::settle(a_pin_window()) };
    assert!(!bar_now().0, "the bar is away");

    // Select `needle` on line 5 (bytes 7..13, the word a double press would take) by hand.
    let (at, line) = (5, "line 5 needle here");
    let start = line.find("needle").expect("the line holds a needle");
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.selection = Some(text_preview::Selection {
                anchor: (at, start),
                caret: (at, start + "needle".len()),
            });
        }
    }

    text_find::open_text_find();
    unsafe { text_find::settle(a_pin_window()) };

    let (open, query, matches, current, ..) = bar_now();
    assert!(open, "the bar comes up over the page");
    assert_eq!(
        query, "needle",
        "and the query is what was selected rather than what the bar was left holding"
    );
    assert_eq!(matches, 2, "which the page is searched for");
    assert_eq!(current, Some(0), "with the reader on the first of them");
    assert_eq!(
        caret_now(),
        ("needle".len(), 0),
        "and the whole of it selected, with the caret at its end"
    );
}

/// A `Ctrl`+`F` on an open bar whose focus is `FindFocus::Page` seeds the new page selection and
/// re-searches: `the_pages_selection()` returns text only when the page has focus (or the bar is
/// closed), so `beta` replaces `alpha`, focus returns to `Field`, and `SearchAgain` finds 2 matches.
/// XREF: `src/ui/preview_window/text_find.rs::open_text_find`,
/// `src/ui/preview_window/text_find.rs::the_pages_selection`.
#[test]
fn a_second_ctrl_f_takes_the_word_picked_out_of_the_page_since() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    put_page(
        "alpha one\nbeta two\nbeta three\n",
        "a-bar-seeded-again.txt",
        240,
        80,
    );

    // Bar up with `alpha` typed and found once (1 match).
    text_find::open_text_find();
    type_into_the_bar("alpha");
    assert_eq!(bar_now().1, "alpha", "the bar holds the typed query");
    assert_eq!(bar_now().2, 1, "which is found once");

    // Page focused (`FindFocus::Page`) and `beta` selected on line 1 by hand: a page press sets `Page`
    // and a double press takes the word under it
    // (`src/ui/preview_window/text_selection.rs::begin_text_selection`).
    if let Ok(mut media) = CURRENT_MEDIA.lock() {
        if let Some(state) = media.as_mut().and_then(|media| media.text_state.as_mut()) {
            state.selection = Some(text_preview::Selection {
                anchor: (1, 0),
                caret: (1, 4),
            });
            state.find.focused = FindFocus::Page;
        }
    }

    text_find::open_text_find();
    unsafe { text_find::settle(a_pin_window()) };

    let (open, query, matches, current, ..) = bar_now();
    assert!(open, "the bar is still the bar it was");
    assert_eq!(query, "beta", "and the query is the word picked out since");
    assert_eq!(matches, 2, "which the page is searched for");
    assert_eq!(
        focus_now(),
        Some(FindFocus::Field),
        "with the query focused"
    );
    assert_eq!(
        caret_now(),
        (4, 0),
        "and the whole of it selected, with the caret at its end"
    );
    assert!(
        current.is_some(),
        "and the reader on a place the new query was found"
    );
}

/// `Enter` and `F3` step the matches forward and wrap (2 matches: `current` 0 -> 1 -> 0 -> 1), with
/// the query field focused and the query untouched; `Step` does not move the caret. (`↑`/`↓` are
/// query history, not steps: `key_edit_with` maps them to `FindEdit::History`.)
/// XREF: `src/ui/preview_window/text_find.rs::key_edit`.
#[test]
fn the_result_keys_still_step_with_the_field_in_hand() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-field-steps.txt");

    text_find::open_text_find();
    type_into_the_bar("needle");
    assert_eq!(
        bar_now().3,
        Some(0),
        "the reader starts on the first needle"
    );

    for (vk, step, expected) in [
        (VK_RETURN, 1, Some(1)),
        (VK_F3, 1, Some(0)),
        (VK_RETURN, 1, Some(1)),
    ] {
        assert_eq!(
            text_find::key_edit(vk.0 as i32),
            Some(FindEdit::Step(step)),
            "{vk:?} is a step through the matches"
        );
        text_find::note(FindEdit::Step(step));
        unsafe { text_find::settle(a_pin_window()) };
        assert_eq!(bar_now().3, expected, "{vk:?} stepped to {expected:?}");
    }

    let (open, query, ..) = bar_now();
    assert!(open, "the bar is still up through all of it");
    assert_eq!(query, "needle", "and the query is untouched");
}

/// `↑`/`↓` walk the run-global `SEARCHED` history newest-first (`step_the_history`: `↑` older, `↓`
/// newer); the first `↑` saves the typed query in `history_draft`, `↓` past the newest entry restores
/// it (`seed` + `select_all`), `↑` at the oldest stays, and a typed edit clears the step (`take_settled`).
/// XREF: `src/ui/preview_window/text_find.rs::step_the_history`,
/// `src/ui/preview_window/text_find.rs::remember_the_query`.
#[test]
fn the_arrows_step_through_the_queries_the_run_has_searched() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-history.txt");
    text_find::forget_the_history();

    let key = |edit: FindEdit| {
        text_find::note(edit);
        unsafe { text_find::settle(a_pin_window()) };
    };

    // Two queries committed to `SEARCHED` newest-first: `Step(1)` commits `needle`, `ClearOrClose`
    // commits it again (dedup) and clears the field, then typing `line` and `Close` (cross) commits
    // `line` -> ["line", "needle"]. `remember_the_query` runs on `Step`, non-empty `ClearOrClose`, `Close`.
    text_find::open_text_find();
    type_into_the_bar("needle");
    key(FindEdit::Step(1));
    key(FindEdit::ClearOrClose);
    assert_eq!(bar_now().1, "", "the query is emptied");
    type_into_the_bar("line");
    key(FindEdit::Close);

    // Reopen returns at the kept query (`line`, selected); typing `owls` over it makes `owls` the draft
    // the first `↑` saves.
    text_find::open_text_find();
    type_into_the_bar("owls");
    assert_eq!(bar_now().1, "owls", "the query is the reader's own");
    assert_eq!(bar_now().2, 0, "and the page holds none of it");

    let stepped = |expected: &str, list: &str| {
        key(FindEdit::History(-1));
        assert_eq!(
            bar_now().1,
            expected,
            "{list}: `↑` steps back to {expected}"
        );
        assert_eq!(
            caret_now(),
            (expected.len(), 0),
            "{list}: and the entry is selected, as a seed is"
        );
    };

    stepped("line", "the newest query of the run");
    stepped("needle", "and the one before it");

    // `↑` past the oldest entry (`history.get(next)` is `None`) is a no-op: stays on `needle`, does not
    // wrap to the typed draft.
    key(FindEdit::History(-1));
    assert_eq!(bar_now().1, "needle", "`↑` at the oldest entry stays on it");

    // `↓` back through the same entries; past index 0 it restores the saved draft `owls`.
    key(FindEdit::History(1));
    assert_eq!(bar_now().1, "line", "`↓` steps forward again");
    key(FindEdit::History(1));
    assert_eq!(bar_now().1, "owls", "and the last step is the query typed");
    assert_eq!(
        caret_now(),
        (4, 0),
        "which is selected for what is typed next"
    );
    key(FindEdit::History(1));
    assert_eq!(bar_now().1, "owls", "with nothing after the query typed");

    // A typed char over a stepped entry clears `history_at`/`history_draft` (`take_settled`); the next
    // `↑` saves `n` as draft and starts again at the newest entry (`line`).
    key(FindEdit::History(-1));
    assert_eq!(bar_now().1, "line");
    type_into_the_bar("n");
    assert_eq!(bar_now().1, "n", "the typed character replaced the entry");
    key(FindEdit::History(-1));
    assert_eq!(
        bar_now().1,
        "line",
        "and the history starts at the newest entry again"
    );
}

/// `press_the_field`/`drag` on `card.query`: a press places the caret (`dragging = true`), a drag
/// extends to the boundary under x, a drag clamped to the current boundary changes nothing, release
/// clears `dragging`, and a press with `click_run >= 2` inside `within_double_click` takes the word
/// run at the press point.
/// XREF: `src/ui/preview_window/text_find.rs::press_the_field`,
/// `src/ui/preview_window/pin_input.rs::within_double_click`.
#[test]
fn a_press_in_the_field_places_the_caret_and_a_double_press_takes_its_word() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    // 420x140 page: room for the card row (`find_bar_layout` zeroes `FindBar` when
    // `height - margin < padding * 2 + row`, and a zeroed card answers no hits).
    a_tall_page_with_two_needles("a-bar-field-pressed.txt");

    text_find::open_text_find();
    type_into_the_bar("one two");

    let field_now = || {
        CURRENT_MEDIA
            .lock()
            .ok()
            .and_then(|media| {
                media
                    .as_ref()
                    .and_then(|media| media.text_state.as_ref())
                    .map(|state| (state.find.field.caret(), state.find.field.selection()))
            })
            .expect("a pinned page keeps a find bar")
    };

    let card = text_find::find_bar()
        .expect("the card the bar is drawn in")
        .card;
    let (left, y) = (card.query.left, middle_of(card.query).1);

    assert!(text_find::press(left, y), "the query's row is the card's");
    assert_eq!(
        field_now().0,
        0,
        "a press at the field's left edge is its beginning"
    );
    assert!(
        text_find::a_control_is_held(),
        "and it takes the pointer for the drag that may follow"
    );
    assert!(
        !text_find::drag(card.query.left - 20),
        "a drag that stays on the same character moves nothing"
    );
    assert_eq!(field_now(), (0, None));
    assert!(text_find::release(), "the release ends the drag");

    // Drag to `card.query.right + 20` selects the whole query `(0, 7)`; release clears the drag
    // (`a_control_is_held()` false).
    assert!(text_find::press(left, y));
    assert!(
        text_find::drag(card.query.right + 20),
        "a drag to another place grows the selection"
    );
    assert_eq!(field_now().1, Some((0, 7)), "the whole query is selected");
    assert!(text_find::release());
    assert!(!text_find::a_control_is_held());

    // Presses at the same point land inside `within_double_click`'s time/box rule, so `click_run` is >= 2
    // and `press_the_field` selects `word_at` — the run `one` (0..3) — not a caret.
    assert!(text_find::press(left, y));
    assert!(text_find::press(left, y));
    assert_eq!(
        field_now().1,
        Some((0, 3)),
        "the word under the pointer, whole"
    );
    assert!(text_find::release());
}

/// Last-focused surface (`FindState::focused`: `FindFocus::{Field, Page}`).
fn focus_now() -> Option<FindFocus> {
    CURRENT_MEDIA.lock().ok().and_then(|media| {
        media
            .as_ref()
            .and_then(|media| media.text_state.as_ref())
            .map(|state| state.find.focused)
    })
}

/// Whether `TextPreviewState::selection` is present and non-empty (`Selection::is_empty` false).
fn the_page_has_a_selection() -> bool {
    CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .and_then(|state| state.selection)
                .map(|selection| !selection.is_empty())
        })
        .unwrap_or(false)
}

/// `Ctrl`+`C` decision without touching the clipboard: notes `FindEdit::Copy` and reads `take_settled`'s
/// `(settled.copy, settled.copy_page)` through
/// `src/ui/preview_window/text_find.rs::the_copy_a_batch_decided_for_a_test`.
/// `(Some(text), false)` = query selection; `(None, true)` = page copy (`copy_text_preview`).
fn a_copy_now() -> (Option<String>, bool) {
    text_find::note(FindEdit::Copy);
    text_find::the_copy_a_batch_decided_for_a_test().expect("a copy is a batch of one")
}

/// Page with a whole-page selection (sentinel `(0,0)..(MAX,MAX)`) and a bar holding `needle` fully
/// selected: `Ctrl`+`C` has two selections to choose between. The page is selected first so
/// `open_text_find` seeds from it; `ClearOrClose` then empties the field before `needle` is typed.
fn a_page_and_a_query_both_selected(name: &str) {
    a_page_with_two_needles(name);

    begin_text_selection(20, 10);
    unsafe { select_all_text_preview(a_pin_window()) };
    assert!(
        the_page_has_a_selection(),
        "the page has a selection to be copied"
    );

    text_find::open_text_find();
    // Open seeded the query with the page selection's first line; `ClearOrClose` empties it (bar stays
    // open, focus `Field`) so the typed `needle` is the query under test.
    text_find::note(FindEdit::ClearOrClose);
    unsafe { text_find::settle(a_pin_window()) };
    type_into_the_bar("needle");
    text_find::note(FindEdit::SelectAll);
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        focus_now(),
        Some(FindFocus::Field),
        "opening the bar focuses its query"
    );
}

/// `Ctrl`+`C` under an open bar copies the surface the reader was last in (`FindFocus`), not a fixed
/// one: `Field` focused with a query selection copies the query (`(Some("needle"), false)`); a page
/// press/drag sets `Page` and the page's selection wins (`(None, true)`); with the focused surface
/// holding no selection, `copy_target` falls back to the other surface's selection.
/// `open_text_find`/`press_the_field` set `Field`; `begin_text_selection`/`extend_text_selection` set `Page`.
#[test]
fn a_copy_under_the_bar_is_the_surface_the_reader_was_last_in() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_and_a_query_both_selected("a-bar-copy-field.txt");

    // Focus is `Field` with `needle` fully selected: the query wins even though the page still holds a
    // selection (`(Some("needle"), false)`).
    assert_eq!(
        a_copy_now(),
        (Some("needle".to_string()), false),
        "the query's selection is copied while the query is what the reader was last in"
    );

    // A press + drag in the page sets `FindFocus::Page` and makes a page selection: the page wins now
    // (`(None, true)`) though the query still holds a selection.
    assert!(begin_text_selection(20, 10));
    assert!(
        extend_text_selection(120, 20).is_some(),
        "the press is a drag in the page, which is a selection made there"
    );
    assert_eq!(
        focus_now(),
        Some(FindFocus::Page),
        "a press or a drag in the page focuses the page"
    );
    assert!(
        the_page_has_a_selection(),
        "and the page has a selection to copy"
    );
    assert_eq!(
        a_copy_now(),
        (None, true),
        "the page's own copy is the chord's once the page is what the reader was last in, though the \
         query still holds a selection"
    );

    // `Field` focused with no query selection falls back to the page (`copy_target` -> `CopyTarget::Page`):
    // the first `open_text_find` seeds from the drag selection (focus was `Page`); the second (focus now
    // `Field`) only `select_all`s the query; `Move(CharacterRight, false)` collapses the selection to a
    // caret, leaving `Field` focused with nothing selected while the query text stays `seeded`.
    text_find::open_text_find();
    assert_eq!(focus_now(), Some(FindFocus::Field));
    let seeded = bar_now().1;
    assert_ne!(seeded, "", "the drag's selection is what the chord seeded");
    text_find::open_text_find();
    text_find::note(FindEdit::Move(
        text_find_field::Motion::CharacterRight,
        false,
    ));
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(
        (bar_now().1, a_copy_now()),
        (seeded, (None, true)),
        "a query with nothing selected gives the chord back to the page"
    );
}

/// `Field` focused with an empty `selected_text()` copies the page: `copy_target` returns
/// `CopyTarget::Page` (`settled.copy_page = true`) for both an empty query (after `ClearOrClose`) and
/// a typed caret query (a caret is not a selection).
/// XREF: `src/ui/preview_window/text_find.rs::copy_target`.
#[test]
fn a_copy_with_nothing_selected_in_the_query_is_the_page_s() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_page_with_two_needles("a-bar-copy-page-only.txt");

    // Page selected (`select_all_text_preview`), bar opened over it (seeds from the page selection, focus
    // `Field`), `Esc` clears the query; the page selection stays.
    begin_text_selection(20, 10);
    unsafe { select_all_text_preview(a_pin_window()) };
    text_find::open_text_find();
    assert_eq!(focus_now(), Some(FindFocus::Field));
    text_find::note(FindEdit::ClearOrClose);
    unsafe { text_find::settle(a_pin_window()) };
    assert_eq!(bar_now().1, "", "the query is empty again");

    assert_eq!(
        a_copy_now(),
        (None, true),
        "an empty query has nothing to copy, so the page's selection is the chord's"
    );

    // Typed `needle` leaves a caret and no selection: `selected_text()` is empty -> still `(None, true)`.
    type_into_the_bar("needle");
    assert_eq!(
        a_copy_now(),
        (None, true),
        "typing moves the caret and selects nothing, so the page is still what is copied"
    );
}

/// The card is laid out clear of the page scrollbar: `find_bar_over` passes `state.scrollbar.is_some()`,
/// so `find_bar_layout`'s `scrollbar_room` takes the scrollbar column (`padding + bar + gap`) out of
/// the right edge, putting `panel.right` left of `scrollbar.track.0` and inside `state.width`.
/// XREF: `src/ui/preview_window/text_find.rs::find_bar_over`,
/// `src/text/pin_chrome/find_bar.rs::find_bar_layout`.
#[test]
fn the_card_is_laid_out_clear_of_the_pages_scrollbar() {
    let _room = the_room_to_itself();
    let _pin = PinPutBack::take();
    stand_pin(Some(PinnedPreview::for_test()));
    a_tall_page_with_two_needles("a-bar-scrollbar.txt");
    text_find::open_text_find();

    let card = text_find::find_bar().expect("the bar is up").card;
    let (track_left, page_right) = CURRENT_MEDIA
        .lock()
        .ok()
        .and_then(|media| {
            media
                .as_ref()
                .and_then(|media| media.text_state.as_ref())
                .map(|state| {
                    (
                        state.scrollbar.expect("more lines than the box holds"),
                        state.width,
                    )
                })
        })
        .map(|(scrollbar, width)| (scrollbar.track.0, width as i32))
        .expect("a pinned page keeps its scrollbar");

    assert!(
        card.panel.right <= track_left,
        "the card ends at or left of the scrollbar's own column"
    );
    assert!(
        card.panel.right < page_right,
        "which is inside the page's right edge it used to reach"
    );
}
