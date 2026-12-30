//! Caret moves for a page of text: every `Motion` resolves against the document's drawn lines
//! (`Place` = document line + char column), never against painted/wrapped rows of the frame.
//!
//! WHY: a line too long for the box is one document line however many rows it takes, and the
//! screenful scrolls under the caret; a move computed against the frame would count rows the
//! document does not have and would need re-asking after every scroll. The caller resolves queued
//! moves against `src/text/text_preview/document.rs::drawn_lines_held` and paints the result via
//! `src/text/text_preview/frame.rs::render_scrolled`.
//!
//! Goal column: vertical moves keep the aimed document column (`Option<usize>`) across short lines
//! and drop it on any non-vertical move (`Motion::is_vertical`), so `↓` over a short line then `↓`
//! again returns to the original column. UNIT: column = char index from line start (0..=chars),
//! not bytes and not a wrapped-row offset.
//!
//! Pure functions, no painting, no key handling: `src/ui/preview_window/text_caret.rs::command_move`
//! maps `PinCommand` -> `Motion`.

use super::document::Place;
use super::frame::is_word_character;

/// One caret move, named by direction and unit; `moved` resolves it to a document `Place`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum Motion {
    /// One char back; at column 0 crosses to the previous line's end; clamped at `(0, 0)`.
    Left,
    /// One char on; at a line's end crosses to column 0 of the next line; clamped at the last
    /// line's end.
    Right,
    /// Start of the word before the caret; non-word chars are skipped as gaps (see `word_left`).
    WordLeft,
    /// Start of the word after the caret; gaps skipped (see `word_right`).
    WordRight,
    /// One line up at the goal column; a short target line clamps to its end.
    Up,
    /// One line down at the goal column; same clamping.
    Down,
    /// Column 0 of the caret's own line.
    LineStart,
    /// End of the caret's own line: column == char count (the position before the line break).
    LineEnd,
    /// `(0, 0)`.
    DocumentStart,
    /// End of the last line: `(last, chars of last line)` (not the last character's index).
    DocumentEnd,
    /// `step` lines up at the goal column (same as `Up` by `step` lines). `step` is in `lines`
    /// units; the caller passes the frame's visible row count
    /// (`src/ui/preview_window/text_caret.rs::visible_lines`).
    ScreenUp(usize),
    /// `step` lines down at the goal column.
    ScreenDown(usize),
}

impl Motion {
    /// CONTRACT: true only for `Up`, `Down`, `ScreenUp(_)` and `ScreenDown(_)`: the moves that
    /// keep `goal`. Every other move leaves the caret where the reader put it, so `moved` returns
    /// `None` for the kept goal and the next vertical move aims from the new column.
    pub fn is_vertical(self) -> bool {
        matches!(
            self,
            Motion::Up | Motion::Down | Motion::ScreenUp(_) | Motion::ScreenDown(_)
        )
    }
}

/// Resolve `motion` for `caret` over `lines` (document drawn lines), returning `(place, kept)`.
///
/// CONTRACT:
/// - `lines.is_empty()` -> `(caret, goal)` unchanged.
/// - `caret.0` clamps to `lines.len() - 1`; `caret.1` clamps to that line's char count.
/// - `aimed = goal.unwrap_or(here)` where `here` is the clamped current column. Vertical moves
///   return `Some(aimed)` (even when landing on a short line clamps the place); non-vertical
///   moves return `None`.
/// - A vertical move past the top/bottom clamps to the end line but still lands at `aimed`
///   (bounded by that line's length), so it only stays put when `goal == None` (or `goal` equals
///   the caret's clamped column).
pub fn moved(
    lines: &[String],
    caret: Place,
    motion: Motion,
    goal: Option<usize>,
) -> (Place, Option<usize>) {
    if lines.is_empty() {
        return (caret, goal);
    }

    let last = lines.len() - 1;
    let (line, character) = (caret.0.min(last), caret.1);
    let here = character.min(lines[line].chars().count());

    // Column a vertical move aims at: the kept goal, or the caret's own clamped column when this
    // move starts a vertical run.
    let aimed = goal.unwrap_or(here);

    let place = match motion {
        Motion::Left => left(lines, line, here),
        Motion::Right => right(lines, line, here, last),
        Motion::WordLeft => word_left(lines, line, here),
        Motion::WordRight => word_right(lines, line, here, last),
        Motion::Up => vertical(lines, line, aimed, -1),
        Motion::Down => vertical(lines, line, aimed, 1),
        Motion::ScreenUp(step) => vertical(lines, line, aimed, -(step as i64)),
        Motion::ScreenDown(step) => vertical(lines, line, aimed, step as i64),
        Motion::LineStart => (line, 0),
        Motion::LineEnd => (line, line_characters(lines, line)),
        Motion::DocumentStart => (0, 0),
        Motion::DocumentEnd => (last, line_characters(lines, last)),
    };

    let kept = if motion.is_vertical() {
        Some(aimed)
    } else {
        None
    };
    (place, kept)
}

/// Char count of `lines[line]` (0 when out of range): the end column of a `Place` on that line.
fn line_characters(lines: &[String], line: usize) -> usize {
    lines.get(line).map_or(0, |text| text.chars().count())
}

/// One char back: within the line, wrapping to the previous line's end at column 0, clamped to
/// `(0, 0)` at the document top.
fn left(lines: &[String], line: usize, at: usize) -> Place {
    if at > 0 {
        (line, at - 1)
    } else if line > 0 {
        (line - 1, line_characters(lines, line - 1))
    } else {
        (0, 0)
    }
}

/// One char on: within the line, wrapping to column 0 of the next line, or staying at the last
/// line's end.
fn right(lines: &[String], line: usize, at: usize, last: usize) -> Place {
    let end = line_characters(lines, line);
    if at < end {
        (line, at + 1)
    } else if line < last {
        (line + 1, 0)
    } else {
        (line, end)
    }
}

/// Chars of `lines[line]` (empty when out of range), so word moves index by char column.
fn characters_of(lines: &[String], line: usize) -> Vec<char> {
    lines
        .get(line)
        .map(|text| text.chars().collect())
        .unwrap_or_default()
}

/// Start of the word before `at`: walks backwards over any non-word gap, then over the word
/// (`is_word_character`). When the walk lands at column 0 of a non-first line (word starts at
/// column 0, only gap precedes, or `at == 0`), it continues from the previous line's end and
/// repeats; at line 0 it returns column 0.
fn word_left(lines: &[String], line: usize, at: usize) -> Place {
    let mut line = line;
    let mut at = at;

    loop {
        let characters = characters_of(lines, line);
        while at > 0 && !is_word_character(characters[at - 1]) {
            at -= 1;
        }
        while at > 0 && is_word_character(characters[at - 1]) {
            at -= 1;
        }
        // `at > 0`: the walk stopped inside this line (start of a word, or line start with only a
        // gap before it) -> return. `at == 0` with `line > 0`: nothing of this line lies before
        // the caret, so continue from the end of the line above.
        if at > 0 || line == 0 {
            return (line, at);
        }
        // Continue from the previous line's end; the loops above skip its gap/word.
        line -= 1;
        at = line_characters(lines, line);
    }
}

/// Start of the word after `at`: walks forward over the current word, then over any non-word gap
/// to the next word, crossing line ends and empty lines. Returns the end of the last line when no
/// word follows.
fn word_right(lines: &[String], line: usize, at: usize, last: usize) -> Place {
    let mut line = line;
    let mut at = at;

    loop {
        let characters = characters_of(lines, line);
        while at < characters.len() && is_word_character(characters[at]) {
            at += 1;
        }
        while at < characters.len() && !is_word_character(characters[at]) {
            at += 1;
        }
        if at < characters.len() || line == last {
            return (line, at);
        }
        // At the line's end with lines below: continue at column 0 of the next line (empty lines
        // loop through here).
        line += 1;
        at = 0;
    }
}

/// `step` lines up or down (negative = up), clamped to `0..=last`, column `column` clamped to the
/// target line's char count. At either end line the target is the current line and the column is
/// re-aimed at `column`; with `goal == None` (`column == current clamped column`) the caret stays
/// put, which is what makes a held key at the last line leave the page standing.
fn vertical(lines: &[String], line: usize, column: usize, step: i64) -> Place {
    let last = lines.len() - 1;
    let target = (line as i64 + step).clamp(0, last as i64) as usize;
    (target, column.min(line_characters(lines, target)))
}
