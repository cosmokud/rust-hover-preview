//! Find bar query field: text, caret, anchor/selection, and every edit that can change them.
//!
//! INVARIANT: every index in `Field` (`caret`, `anchor`, snapshot ends, selection/word ranges) is a
//! UTF-8 byte offset on a char boundary; edits slice only at boundaries (`boundary_at_or_before`,
//! `previous_boundary`, `next_boundary`, `src/text/text_preview/frame.rs::run_at`).
//!
//! CONTRACT: no screen knowledge here — caret drawing, glyph widths and press-to-place mapping live
//! in the card (`src/text/pin_chrome/find_bar.rs::query_index_at`,
//! `src/ui/preview_window/text_find.rs`); every edit/selection/undo is testable without a window.
//!
//! WHY undo snapshots the whole field: undo restores text, caret and anchor together so the caret
//! lands where it was. A typed run is one snapshot (`Field::typing`), so undo removes the word.

use super::*;

/// Maximum query length in characters (`room`, `sanitize_pasted`, `seed`).
/// UNIT: Unicode scalar values, not bytes. A query is one line in a one-row field; a whole-document
/// paste is capped so the search never walks an unreadable query (`paste`).
pub(super) const QUERY_LIMIT: usize = 512;

/// Maximum snapshots kept per undo/redo stack; `cap` drops the oldest.
/// UNIT: edits. A query holds at most `QUERY_LIMIT` characters, so a deeper stack costs more than the query.
const UNDO_DEPTH: usize = 100;

/// Caret move request: direction and unit resolved against the current text by `Field::move_caret`
/// (never a stored place).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Motion {
    CharacterLeft,
    CharacterRight,
    WordLeft,
    WordRight,
    Home,
    End,
}

/// Query text, caret, anchor (selection is the range between them), and undo/redo stacks.
///
/// INVARIANT: `anchor == caret` means no selection; otherwise the selection is the ordered range
/// between them. Either end may be earlier: `Shift`+`←` puts the caret before the anchor, and
/// `selection`/`cut`/`selected_text` always use document order.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub(super) struct Field {
    text: String,
    caret: usize,
    anchor: usize,
    undo: Vec<Snapshot>,
    redo: Vec<Snapshot>,
    /// Whether the previous edit was a single typed character, so the next typed character joins
    /// one undo snapshot. Caret moves, deletes, pastes, seeds, clears and selections reset it
    /// (`snapshot`, `insert`).
    typing: bool,
}

/// Whole-field undo snapshot: query text, caret and anchor.
#[derive(Clone, Debug, PartialEq, Eq)]
struct Snapshot {
    text: String,
    caret: usize,
    anchor: usize,
}

impl Field {
    /// Query as the search reads it.
    pub(super) fn text(&self) -> &str {
        &self.text
    }

    /// Caret byte offset (active end of the selection; always on a char boundary).
    pub(super) fn caret(&self) -> usize {
        self.caret
    }

    /// Selection anchor byte offset (fixed end while extending; equals `caret` with no selection).
    pub(super) fn anchor(&self) -> usize {
        self.anchor
    }

    /// Selected byte range `(start, end)` in document order, or `None` when `anchor == caret`.
    pub(super) fn selection(&self) -> Option<(usize, usize)> {
        (self.anchor != self.caret).then_some(if self.anchor < self.caret {
            (self.anchor, self.caret)
        } else {
            (self.caret, self.anchor)
        })
    }

    /// Selected text clone for copy/cut; empty when no selection.
    pub(super) fn selected_text(&self) -> String {
        match self.selection() {
            Some((start, end)) => self.text[start..end].to_string(),
            None => String::new(),
        }
    }

    /// Select the whole query (`anchor = 0`, `caret = len`, `typing = false`); no undo snapshot.
    /// Callers: `Ctrl`+`A`, `Ctrl`+`F` over an open bar
    /// (`src/ui/preview_window/text_find.rs::open_text_find`), a second double-press on the selected
    /// word (`select_word`).
    pub(super) fn select_all(&mut self) {
        self.anchor = 0;
        self.caret = self.text.len();
        self.typing = false;
    }

    /// Clear the query and place caret/anchor at 0 (`typing = false`), recording one undo snapshot
    /// unless already empty. `Esc` on a bar holding text clears it; the resulting search removes
    /// highlights.
    pub(super) fn clear(&mut self) {
        if self.text.is_empty() {
            return;
        }

        self.snapshot();
        self.text.clear();
        self.caret = 0;
        self.anchor = 0;
        self.typing = false;
    }

    /// Replace the query with `seeded`'s first line, capped at `QUERY_LIMIT` chars and with control
    /// chars filtered; selects all of it (`anchor = 0`, `caret = len`) and records one undo
    /// snapshot.
    ///
    /// CONTRACT: returns `false` without touching the field when nothing remains after the first
    /// line/control filter. Unlike `paste`/`sanitize_pasted`, spaces are preserved as written (a
    /// selected two-space run seeds two spaces); everything after the first `\r`/`\n` is dropped
    /// because the query is one line. Callers: `Ctrl`+`F` page-selection seed
    /// (`src/ui/preview_window/text_find.rs::open_text_find`) and history steps
    /// (`src/ui/preview_window/text_find.rs::step_the_history`).
    pub(super) fn seed(&mut self, seeded: &str) -> bool {
        let line = seeded.split(['\r', '\n']).next().unwrap_or_default();
        let taken: String = line
            .chars()
            .filter(|character| !character.is_control())
            .take(QUERY_LIMIT)
            .collect();
        if taken.is_empty() {
            return false;
        }

        self.snapshot();
        self.text = taken;
        self.anchor = 0;
        self.caret = self.text.len();
        self.typing = false;
        true
    }

    /// Select the word/run at byte `at` via `word_at`; if that range is already the selection,
    /// select the whole query instead (second double-press on the same word in a one-line query).
    ///
    /// CONTRACT: both ends go through `place_caret`, so the range is char-boundary-safe; records no
    /// undo snapshot (selection is not an edit, like `select_all`). Caller:
    /// `src/ui/preview_window/pin_playlist.rs::press` (playlist search double-click).
    pub(super) fn select_word(&mut self, at: usize) {
        let (start, end) = self.word_at(at);
        if self.selection() == Some((start, end)) {
            self.select_all();
            return;
        }

        self.place_caret(start, false);
        self.place_caret(end, true);
    }

    /// Move the caret to byte `at` (clamped to a char boundary by `boundary_at_or_before`); with
    /// `extend`, keep the anchor and grow the selection, else collapse anchor to `at`. Resets
    /// `typing = false` so the next insert starts a new undo snapshot.
    pub(super) fn place_caret(&mut self, at: usize, extend: bool) {
        let at = boundary_at_or_before(&self.text, at);
        if !extend {
            self.anchor = at;
        }
        self.caret = at;
        // A caret jump ends a typed run: the next character typed records its own snapshot, so
        // undo returns to the place the caret jumped from.
        self.typing = false;
    }

    /// `place_caret`, returning whether `(caret, anchor)` changed; `false` for a move that clamps
    /// to the current boundary (most drag messages).
    pub(super) fn place_caret_changed(&mut self, at: usize, extend: bool) -> bool {
        let before = (self.caret, self.anchor);
        self.place_caret(at, extend);
        (self.caret, self.anchor) != before
    }

    /// Move the caret by `motion`; with `extend` keep the anchor, else collapse it to the target.
    /// Returns whether `(caret, anchor)` changed (repaint needed); resets `typing = false`.
    pub(super) fn move_caret(&mut self, motion: Motion, extend: bool) -> bool {
        let to = match motion {
            Motion::CharacterLeft => previous_boundary(&self.text, self.caret),
            Motion::CharacterRight => next_boundary(&self.text, self.caret),
            Motion::WordLeft => word_left(&self.text, self.caret),
            Motion::WordRight => word_right(&self.text, self.caret),
            Motion::Home => 0,
            Motion::End => self.text.len(),
        };
        // Compare both ends, not the place against `extend`: `Shift`+`←` at query start names
        // `extend` but lands where the caret already is.
        let before = (self.caret, self.anchor);

        if !extend {
            self.anchor = to;
        }
        self.caret = to;
        self.typing = false;
        (self.caret, self.anchor) != before
    }

    /// Insert `character` at the caret, replacing any selection; control chars are ignored.
    ///
    /// CONTRACT: when the query is at `QUERY_LIMIT` chars (`room == 0`) the whole character is
    /// dropped rather than split. A non-control insert with `typing == true` joins the current undo
    /// snapshot instead of recording a new one.
    pub(super) fn insert(&mut self, character: char) {
        if character.is_control() {
            return;
        }

        let (start, end) = self.selection().unwrap_or((self.caret, self.caret));
        if self.room(start, end) == 0 {
            return;
        }

        let joined = self.typing;
        if !joined {
            self.snapshot();
        }
        self.text.replace_range(start..end, &character.to_string());
        self.caret = start + character.len_utf8();
        self.anchor = self.caret;
        self.typing = true;
    }

    /// Delete the selection, else the character before the caret; no-op at offset 0 (no wrap).
    pub(super) fn backspace(&mut self) {
        if let Some((start, end)) = self.selection() {
            self.delete_range(start, end);
            return;
        }

        if self.caret == 0 {
            return;
        }
        let start = previous_boundary(&self.text, self.caret);
        self.delete_range(start, self.caret);
    }

    /// Delete the selection, else the character after the caret; no-op at end (no wrap).
    pub(super) fn delete(&mut self) {
        if let Some((start, end)) = self.selection() {
            self.delete_range(start, end);
            return;
        }

        if self.caret == self.text.len() {
            return;
        }
        let end = next_boundary(&self.text, self.caret);
        self.delete_range(self.caret, end);
    }

    /// `Ctrl`+`Backspace`: delete the selection, else the word before the caret (`word_left`).
    pub(super) fn delete_word_left(&mut self) {
        let (start, end) = self
            .selection()
            .unwrap_or((word_left(&self.text, self.caret), self.caret));
        self.delete_range(start, end);
    }

    /// `Ctrl`+`Delete`: delete the selection, else the word after the caret (`word_right`).
    pub(super) fn delete_word_right(&mut self) {
        let (start, end) = self
            .selection()
            .unwrap_or((self.caret, word_right(&self.text, self.caret)));
        self.delete_range(start, end);
    }

    /// Cut the selection: remove it as one undo edit and return the text; returns an empty string
    /// without editing when nothing is selected.
    pub(super) fn cut(&mut self) -> String {
        let cut = self.selected_text();
        if cut.is_empty() {
            return cut;
        }

        if let Some((start, end)) = self.selection() {
            self.delete_range(start, end);
        }
        cut
    }

    /// Replace the selection with `sanitize_pasted(pasted)`, capped by the field's room (`room`,
    /// chars).
    ///
    /// CONTRACT: an over-limit paste takes the room's worth of chars (not refused whole); empty
    /// sanitized result or zero room is a no-op; otherwise records one undo snapshot and resets
    /// `typing`.
    pub(super) fn paste(&mut self, pasted: &str) {
        let clean = sanitize_pasted(pasted);
        let (start, end) = self.selection().unwrap_or((self.caret, self.caret));
        let room = self.room(start, end);
        if clean.is_empty() || room == 0 {
            return;
        }

        let taken: String = clean.chars().take(room).collect();
        self.snapshot();
        self.text.replace_range(start..end, &taken);
        self.caret = start + taken.len();
        self.anchor = self.caret;
        self.typing = false;
    }

    /// Pop the undo stack into the field, pushing current state to redo; returns `false` if empty.
    /// `restore` resets `typing = false`.
    pub(super) fn undo(&mut self) -> bool {
        let Some(previous) = self.undo.pop() else {
            return false;
        };

        self.redo.push(self.snapshot_now());
        cap(&mut self.redo);
        self.restore(previous);
        true
    }

    /// Pop the redo stack into the field, pushing current state to undo; returns `false` if empty.
    /// `restore` resets `typing = false`.
    pub(super) fn redo(&mut self) -> bool {
        let Some(next) = self.redo.pop() else {
            return false;
        };

        self.undo.push(self.snapshot_now());
        cap(&mut self.undo);
        self.restore(next);
        true
    }

    /// Byte range `(start, end)` of the run at byte `at` (clamped to a char boundary) using the
    /// page run rule (`src/text/text_preview/frame.rs::run_at`): contiguous word chars
    /// (`is_alphanumeric` or `_`), contiguous whitespace, or contiguous other marks each form one
    /// run (`->` is taken whole).
    pub(super) fn word_at(&self, at: usize) -> (usize, usize) {
        text_preview::run_at(&self.text, boundary_at_or_before(&self.text, at))
    }

    /// Characters free under `QUERY_LIMIT` if byte range `start..end` were replaced; counts chars,
    /// not bytes. `start..end` must be char boundaries.
    fn room(&self, start: usize, end: usize) -> usize {
        let held = self.text.chars().count() - self.text[start..end].chars().count();
        QUERY_LIMIT.saturating_sub(held)
    }

    /// Snapshot of current text/caret/anchor for the opposite undo stack.
    fn snapshot_now(&self) -> Snapshot {
        Snapshot {
            text: self.text.clone(),
            caret: self.caret,
            anchor: self.anchor,
        }
    }

    /// Push current state on undo, cap that stack, and clear redo (any edit drops redo history).
    /// A typed run calls this once at its first character (`insert` checks `typing`).
    fn snapshot(&mut self) {
        self.undo.push(self.snapshot_now());
        cap(&mut self.undo);
        self.redo.clear();
    }

    /// Restore a snapshot verbatim and end any typed run (`typing = false`).
    fn restore(&mut self, snapshot: Snapshot) {
        self.text = snapshot.text;
        self.caret = snapshot.caret;
        self.anchor = snapshot.anchor;
        self.typing = false;
    }

    /// Delete byte range `start..end` as one edit, placing caret/anchor at `start`; an empty or
    /// reversed range is a no-op (no snapshot, returns `false`). `start..end` must be char
    /// boundaries.
    fn delete_range(&mut self, start: usize, end: usize) -> bool {
        if start >= end {
            return false;
        }

        self.snapshot();
        self.text.replace_range(start..end, "");
        self.caret = start;
        self.anchor = start;
        self.typing = false;
        true
    }
}

#[cfg(test)]
impl Field {
    /// Test constructor: query `text`, caret/anchor at end, empty undo/redo, `typing = false`.
    pub(super) fn holding(text: &str) -> Self {
        Self {
            text: text.to_string(),
            caret: text.len(),
            anchor: text.len(),
            ..Self::default()
        }
    }
}

/// Caret blink phase (`lit`) and next flip time (`due`).
///
/// CONTRACT: defaults to lit with `due = now`. Any edit or press calls `restart`, drawing the caret
/// solid from that instant (`WHY`: the reader typing sees the caret, not a blink that happened to
/// be off). The preview tick asks `advance` once
/// (`src/ui/preview_window/text_find.rs::the_caret_turned`), never reading a clock itself.
#[derive(Clone, Copy, Debug)]
pub(super) struct CaretBlink {
    lit: bool,
    due: Instant,
}

impl Default for CaretBlink {
    fn default() -> Self {
        Self {
            lit: true,
            due: Instant::now(),
        }
    }
}

impl CaretBlink {
    /// Whether the caret is currently drawn solid.
    pub(super) fn lit(&self) -> bool {
        self.lit
    }

    /// Draw the caret solid from `now` and schedule the next flip at `now + interval`.
    pub(super) fn restart(&mut self, now: Instant, interval: Duration) {
        self.lit = true;
        self.due = now + interval;
    }

    /// Flip `lit` when `now >= due` and reschedule at `now + interval`; returns whether the drawn
    /// phase changed. Late ticks flip once per tick (no catch-up through missed phases).
    pub(super) fn advance(&mut self, now: Instant, interval: Duration) -> bool {
        if now < self.due {
            return false;
        }

        self.lit = !self.lit;
        self.due = now + interval;
        true
    }
}

/// Keep at most `UNDO_DEPTH` snapshots per stack, dropping the oldest (`remove(0)`).
fn cap(stack: &mut Vec<Snapshot>) {
    if stack.len() > UNDO_DEPTH {
        stack.remove(0);
    }
}

/// Collapse pasted text into a one-line query: BOM dropped, any whitespace run (`\r`/`\n`/`\t`
/// included) becomes at most one space, leading/trailing whitespace dropped, non-whitespace control
/// chars dropped, result capped at `QUERY_LIMIT` chars without splitting a char.
///
/// WHY: clipboard paste is the only multi-character input; the search reads the query as one line
/// (`src/text/pin_chrome/find_bar.rs::paint_find_bar`). `seed` deliberately does not use this.
pub(super) fn sanitize_pasted(pasted: &str) -> String {
    let mut clean = String::new();
    let mut space_pending = false;

    for character in pasted.chars() {
        if character == '\u{feff}' {
            continue;
        }
        if character.is_whitespace() {
            space_pending = true;
            continue;
        }
        if character.is_control() {
            continue;
        }

        if space_pending && !clean.is_empty() {
            clean.push(' ');
        }
        space_pending = false;
        clean.push(character);
        if clean.chars().count() >= QUERY_LIMIT {
            break;
        }
    }

    clean
}

/// Greatest char boundary `<= at` (clamped to `text.len()`), so a press/column-mapped byte index is
/// always safe to slice at.
pub(super) fn boundary_at_or_before(text: &str, at: usize) -> usize {
    let mut at = at.min(text.len());
    while at > 0 && !text.is_char_boundary(at) {
        at -= 1;
    }
    at
}

/// `char` boundary before `at`, or `0` at start; `at` must be a char boundary (`at <= text.len()`).
fn previous_boundary(text: &str, at: usize) -> usize {
    text[..at]
        .chars()
        .next_back()
        .map_or(0, |character| at - character.len_utf8())
}

/// `char` boundary after `at`, or `text.len()` at end; `at` must be a char boundary.
fn next_boundary(text: &str, at: usize) -> usize {
    text[at..]
        .chars()
        .next()
        .map_or(text.len(), |character| at + character.len_utf8())
}

/// Start of the word before `at`: skip non-word chars backward, then word chars backward. Word
/// rule: `src/text/text_preview/frame.rs::is_word_character` (`is_alphanumeric` or `_`). `at` must
/// be a char boundary.
fn word_left(text: &str, at: usize) -> usize {
    let mut at = at;

    while at > 0 {
        let before = previous_boundary(text, at);
        if text[before..at]
            .chars()
            .all(text_preview::is_word_character)
        {
            break;
        }
        at = before;
    }
    while at > 0 {
        let before = previous_boundary(text, at);
        if !text[before..at]
            .chars()
            .all(text_preview::is_word_character)
        {
            break;
        }
        at = before;
    }

    at
}

/// End of the word after `at` (start of next word or end): skip word chars forward, then non-word
/// chars forward. Same word rule as `word_left`.
fn word_right(text: &str, at: usize) -> usize {
    let mut at = at;

    while at < text.len() {
        let after = next_boundary(text, at);
        if !text[at..after].chars().all(text_preview::is_word_character) {
            break;
        }
        at = after;
    }
    while at < text.len() {
        let after = next_boundary(text, at);
        if text[at..after].chars().all(text_preview::is_word_character) {
            break;
        }
        at = after;
    }

    at
}
