//! Find bar query-field tests: caret typing, selection, `Ctrl` word chords, one-line paste and
//! the undo/redo stacks (`src/ui/preview_window/text_find_field.rs`).
//!
//! No window here: press-to-byte mapping and caret drawing live in the card
//! (`src/text/pin_chrome/find_bar.rs::query_index_at`), the blink clock in the pin tick
//! (`src/ui/preview_window/text_find.rs::caret_blink`).

use super::*;
use text_find_field::{sanitize_pasted, CaretBlink, Field, Motion, QUERY_LIMIT};

/// Field holding `text` with caret/anchor at its end (`Field::holding`).
fn holding(text: &str) -> Field {
    Field::holding(text)
}

/// `Ctrl`+arrow moves by the page word rule (`src/text/text_preview/frame.rs::is_word_character`: alphanumeric or
/// `_`); non-word marks and spaces are skipped, never landed on.
#[test]
fn a_word_move_crosses_the_marks_between_one_word_and_the_next() {
    let mut field = holding("one_two one-two");

    field.move_caret(Motion::Home, false);
    field.move_caret(Motion::WordRight, false);
    assert_eq!(
        field.caret(),
        8,
        "the first word takes its underscore and stops before the gap"
    );

    field.move_caret(Motion::WordRight, false);
    assert_eq!(
        field.caret(),
        12,
        "and the gap is crossed with the word after it, not stopped in"
    );

    field.move_caret(Motion::WordRight, false);
    assert_eq!(
        field.caret(),
        15,
        "the whole of `two` is one word, to the end"
    );

    field.move_caret(Motion::WordLeft, false);
    assert_eq!(
        field.caret(),
        12,
        "and back across it, stepping into the word"
    );
    field.move_caret(Motion::WordLeft, false);
    assert_eq!(
        field.caret(),
        8,
        "then across the mark to the word before it"
    );
    field.move_caret(Motion::WordLeft, false);
    assert_eq!(
        field.caret(),
        0,
        "and the first word with its underscore whole"
    );
}

/// A double press selects the word at the offset; a second press while that exact range is
/// selected selects the whole query, and a press on another word selects that word again
/// (`Field::select_word`).
#[test]
fn a_double_press_takes_a_word_and_the_same_word_again_takes_the_line() {
    let mut field = holding("cute cat");

    field.select_word(6);
    assert_eq!(
        field.selection(),
        Some((5, 8)),
        "the word the place stands in, and nothing of the one beside it"
    );
    assert_eq!(field.selected_text(), "cat");

    field.select_word(6);
    assert_eq!(
        field.selection(),
        Some((0, 8)),
        "the same word again is the whole of the query"
    );
    assert_eq!(field.selected_text(), "cute cat");

    field.select_word(1);
    assert_eq!(
        field.selected_text(),
        "cute",
        "another word is another word"
    );
    field.select_word(1);
    assert_eq!(
        field.selected_text(),
        "cute cat",
        "and its own second press widens that one"
    );
}

/// Word runs are the page's own (`src/text/text_preview/frame.rs::run_at`): a whitespace gap is a run of its own,
/// and `Field::word_at` clamps the offset to a char boundary so no range splits a character.
#[test]
fn a_word_is_the_pages_run_and_never_half_a_character() {
    let mut field = holding("cute cat");

    field.select_word(4);
    assert_eq!(
        field.selected_text(),
        " ",
        "the gap between two words is a run a press can land in"
    );

    let mut accented = holding("héllo wörld");
    accented.select_word(2);
    let (start, end) = accented.selection().expect("the word the place stands in");
    assert_eq!(
        accented.selected_text(),
        "héllo",
        "a character of more than one byte is one character of the word"
    );
    assert!(
        accented.text().is_char_boundary(start) && accented.text().is_char_boundary(end),
        "and neither end of the range cuts a character in half"
    );
}

/// A typed character lands at the caret and replaces any selection, including one that runs past
/// the caret (`Field::insert`); `QUERY_LIMIT` counts chars, not bytes.
#[test]
fn a_typed_character_lands_at_the_caret_and_replaces_a_selection() {
    let mut field = holding("cd");
    field.place_caret(1, false);
    field.insert('b');
    assert_eq!(field.text(), "cbd");
    assert_eq!(
        (field.caret(), field.anchor()),
        (2, 2),
        "the caret moves past it"
    );

    field.select_all();
    field.insert('x');
    assert_eq!(field.text(), "x", "the selected query is replaced whole");
    assert_eq!((field.caret(), field.anchor()), (1, 1));

    // `QUERY_LIMIT` counts chars, not bytes (`Field::room`): `é` x (QUERY_LIMIT - 1) leaves room
    // for one char, so 2-byte `ß` fits whole and `z` is dropped.
    let mut full = Field::holding(&"é".repeat(QUERY_LIMIT - 1));
    full.insert('ß');
    full.insert('z');
    assert_eq!(full.text().chars().count(), QUERY_LIMIT);
    assert!(
        full.text().ends_with('ß'),
        "the character that fits is whole"
    );
}

/// Backspace/Delete remove the selection first, else one character; both no-op at their edge
/// (offset 0 for backspace, `len` for delete — no wrap, no panic).
#[test]
fn a_backspace_and_a_delete_take_one_character_or_the_selection() {
    let mut field = holding("ab");
    field.backspace();
    assert_eq!(
        field.text(),
        "a",
        "a backspace takes the character before the caret"
    );

    field.place_caret(0, false);
    field.backspace();
    assert_eq!(
        field.text(),
        "a",
        "and nothing at the beginning of the query"
    );

    field.place_caret(1, false);
    field.delete();
    assert_eq!(field.text(), "a", "a delete at the end takes nothing");

    field.place_caret(0, false);
    field.delete();
    assert_eq!(
        field.text(),
        "",
        "and a delete before the last character takes it"
    );

    // A selection is what either key takes first, whichever side of the anchor the caret is on.
    let mut field = holding("one two");
    field.place_caret(7, false);
    field.place_caret(4, true);
    assert_eq!(field.selection(), Some((4, 7)));
    field.backspace();
    assert_eq!(field.text(), "one ");
    assert_eq!(field.caret(), 4);

    let mut field = holding("one two");
    field.select_all();
    field.delete();
    assert_eq!(
        field.text(),
        "",
        "the whole query goes with the caret at its start"
    );
    assert_eq!(field.caret(), 0);
}

/// `Ctrl`+Backspace deletes `word_left(caret)..caret`, `Ctrl`+Delete deletes
/// `caret..word_right(caret)` (`src/text/text_preview/frame.rs::is_word_character` runs); both take the selection
/// first, and each range includes any non-word gap its scan crosses.
#[test]
fn the_word_deletes_take_the_run_beside_the_caret_and_nothing_at_the_edges() {
    let mut field = holding("one two three");

    field.delete_word_left();
    assert_eq!(field.text(), "one two ");
    assert_eq!(field.caret(), 8, "the caret stands where the word began");

    field.delete_word_left();
    assert_eq!(field.text(), "one ", "the gap before it goes with the word");

    field.place_caret(0, false);
    field.delete_word_left();
    assert_eq!(
        field.text(),
        "one ",
        "nothing before the beginning of the query"
    );

    field.delete_word_right();
    assert_eq!(field.text(), "", "and the word after a caret at its start");

    let mut field = holding("one two");
    field.place_caret(4, false);
    field.delete_word_right();
    assert_eq!(
        field.text(),
        "one ",
        "a forward delete takes the word it stands on"
    );

    let mut field = holding("one two");
    field.place_caret(7, false);
    field.delete_word_right();
    assert_eq!(
        field.text(),
        "one two",
        "and nothing at the end of the query"
    );

    let mut field = holding("one two");
    field.place_caret(0, false);
    field.place_caret(3, true);
    field.delete_word_right();
    assert_eq!(
        field.text(),
        " two",
        "the selection is what the key takes first"
    );
}

/// Caret motion moves by character/word/Home/End; `Shift` keeps the anchor (extends the
/// selection), a plain move collapses anchor to caret.
#[test]
fn a_caret_move_extends_with_shift_and_collapses_without_it() {
    let mut field = holding("one two");

    field.move_caret(Motion::Home, false);
    field.move_caret(Motion::CharacterRight, true);
    field.move_caret(Motion::CharacterRight, true);
    assert_eq!(field.selection(), Some((0, 2)));
    assert_eq!(field.caret(), 2, "the caret is the focus end");

    field.move_caret(Motion::WordRight, true);
    assert_eq!(
        field.selection(),
        Some((0, 4)),
        "and word-wise extends the same range"
    );

    field.move_caret(Motion::CharacterLeft, false);
    assert_eq!(
        field.selection(),
        None,
        "a move without Shift collapses the selection"
    );
    assert_eq!((field.caret(), field.anchor()), (3, 3));

    field.move_caret(Motion::End, false);
    assert_eq!(field.caret(), 7, "End is the query's end");
    field.move_caret(Motion::Home, true);
    assert_eq!(
        field.selection(),
        Some((0, 7)),
        "and Shift+Home takes all of it"
    );
}

/// Select All then a typed character replaces the whole query as one edit; one undo restores
/// text, caret and anchor — the pre-insert selection (`Field::undo`).
#[test]
fn select_all_then_typing_replaces_the_query_and_undo_puts_it_back() {
    let mut field = holding("needle");
    field.select_all();
    assert_eq!(field.selection(), Some((0, 6)));

    field.insert('x');
    assert_eq!(field.text(), "x");

    assert!(field.undo());
    assert_eq!(field.text(), "needle");
    assert_eq!(
        field.selection(),
        Some((0, 6)),
        "undo puts the selection back as well as the query"
    );
}

/// `selected_text` (copy) returns the selection and leaves the field; `Field::cut` removes it as
/// one undo edit and places caret/anchor at the selection start.
#[test]
fn a_copy_takes_the_selection_and_a_cut_takes_it_out() {
    let mut field = holding("one two");
    field.place_caret(0, false);
    field.place_caret(3, true);

    assert_eq!(field.selected_text(), "one");
    assert_eq!(field.cut(), "one");
    assert_eq!(field.text(), " two");
    assert_eq!(field.caret(), 0);

    field.place_caret(0, false);
    field.place_caret(4, true);
    assert_eq!(field.selected_text(), " two");
    assert_eq!(field.text(), " two", "a copy leaves the query as it was");
}

/// `sanitize_pasted` collapses clipboard text to one query line: BOM dropped, whitespace runs to
/// one space, leading/trailing whitespace and other control chars dropped, result capped at
/// `QUERY_LIMIT` chars. `Field::paste` then takes only the field's remaining char room.
#[test]
fn a_paste_is_made_one_line_before_it_reaches_the_query() {
    assert_eq!(
        sanitize_pasted("one\r\ntwo\tthree"),
        "one two three",
        "the three breaks a selection can carry are spaces"
    );
    assert_eq!(
        sanitize_pasted("\u{feff}needle"),
        "needle",
        "a byte-order mark is not part of the query it introduces"
    );
    assert_eq!(
        sanitize_pasted("a\u{0007}b\u{001b}c"),
        "abc",
        "a bell and an escape are dropped rather than turned into marks"
    );
    assert_eq!(
        sanitize_pasted("  one      two  "),
        "one two",
        "a run of whitespace is one space, and one at either end is none"
    );
    assert_eq!(sanitize_pasted("\n\t \r\n"), "");

    let long: String = "x".repeat(QUERY_LIMIT + 40);
    assert_eq!(
        sanitize_pasted(&long).chars().count(),
        QUERY_LIMIT,
        "a pasted document is capped at a query"
    );

    // A paste into a field with little room left takes only what fits, whole chars at a time.
    let mut field = Field::holding(&"é".repeat(QUERY_LIMIT - 2));
    field.paste("abcd");
    assert_eq!(field.text().chars().count(), QUERY_LIMIT);
    assert!(field.text().ends_with("ab"));
}

/// Undo restores the whole field and redo replays it; consecutive typed characters share one
/// undo entry (`Field::typing`), and a caret move, delete, paste or selection ends that run
/// (`Field::snapshot`).
#[test]
fn consecutive_typing_is_one_undo_and_a_caret_jump_begins_another() {
    let mut field = Field::default();
    for character in "abc".chars() {
        field.insert(character);
    }
    assert_eq!(field.text(), "abc");

    assert!(field.undo());
    assert_eq!(field.text(), "", "the whole run of typing goes at once");
    assert!(field.redo());
    assert_eq!(field.text(), "abc", "and redo puts the run back");

    // Caret jump ends the typed run: the insert before it and the one after are two undo entries.
    let mut field = holding("ab");
    field.place_caret(1, false);
    field.insert('x');
    field.place_caret(3, false);
    field.insert('y');
    assert_eq!(field.text(), "axby");
    assert!(field.undo());
    assert_eq!(field.text(), "axb", "only the run since the jump goes");
    assert!(field.undo());
    assert_eq!(field.text(), "ab", "and the character before it next");

    // Undo stack empty; a new edit snapshots and clears redo, so redo() fails afterwards.
    assert!(!field.undo());
    let mut field = holding("ab");
    field.insert('c');
    assert!(field.undo());
    field.insert('d');
    assert!(
        !field.redo(),
        "a new edit gives up the redo it cannot reach"
    );
}

/// `Field::word_at` uses `src/text/text_preview/frame.rs::run_at`: alphanumeric or `_` is one run, whitespace is a
/// run, any other marks (e.g. `->`) form one run; offset >= len gives `(len, len)`.
#[test]
fn a_double_click_takes_the_word_under_it_by_the_pages_own_run_rule() {
    let field = holding("one->two 3_x");

    assert_eq!(field.word_at(1), (0, 3), "a letter is its word");
    assert_eq!(
        field.word_at(3),
        (3, 5),
        "the whole of `->` and not one of its marks"
    );
    assert_eq!(field.word_at(6), (5, 8), "the word after it");
    assert_eq!(field.word_at(8), (8, 9), "the gap is a run of its own");
    assert_eq!(
        field.word_at(9),
        (9, 12),
        "and the underscore keeps `3_x` one word"
    );
    assert_eq!(
        field.word_at(12),
        (12, 12),
        "past the end of the query there is no word to take"
    );
}

/// `CaretBlink`: an edit calls `restart`, drawing solid until `now + interval`; `advance` flips
/// `lit` at most once per call when `now >= due` and reschedules at `now + interval`. The
/// interval is `src/ui/preview_window/text_find.rs::caret_blink` (system blink rate, fallback
/// 530 ms).
#[test]
fn the_caret_is_solid_from_an_edit_and_blinks_once_an_interval() {
    let now = Instant::now();
    let interval = Duration::from_millis(530);
    let mut blink = CaretBlink::default();

    blink.restart(now, interval);
    assert!(blink.lit(), "an edit leaves the caret solid");
    assert!(
        !blink.advance(now + Duration::from_millis(500), interval),
        "nothing turns over before the interval"
    );
    assert!(blink.lit());

    assert!(blink.advance(now + Duration::from_millis(531), interval));
    assert!(!blink.lit(), "and the first blink is the caret going off");
    assert!(blink.advance(now + Duration::from_millis(1062), interval));
    assert!(blink.lit(), "and coming back");

    blink.restart(now + Duration::from_millis(1100), interval);
    assert!(blink.lit(), "another edit makes it solid again");
}
