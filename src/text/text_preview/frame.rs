//! Frame API: preview options, the scrollbar, and the painted lines a pointer or selection is
//! measured against.
//!
//! Entry points: `measure` reports the size a preview wants before anything is painted;
//! `render_scrolled` and `render_scrolled_held` lay the document out for the settled box and paint
//! it. Document parsing lives in [`super::document`], layout and painting in [`super::layout`].

use super::document::{document, document_held};
use super::layout::{layout, paint, scrollbar_geometry};
use crate::config::config::{MarkdownMode, TextTheme};
use crate::text::text_paint::{DibSurface, TextMetrics};
use crate::text::text_theme;
use std::path::Path;
use std::sync::Arc;
use windows::Win32::Foundation::RECT;
use windows::Win32::Graphics::Gdi::{CreateCompatibleDC, DeleteDC};

/// Options one preview is built with; passed in rather than read from config inside this module so
/// one page's measure and paint share them, and `DocKey` (`src/text/text_preview/document.rs`) takes
/// its identity fields (`theme`, `markdown_mode`) from the same values.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TextPreviewOptions {
    pub theme: TextTheme,
    pub markdown_mode: MarkdownMode,
    /// Font scale percent layered on the display's height share: `TextMetrics::for_screen_height`
    /// scales glyphs, line spacing and padding together by
    /// `screen_height / TEXT_FONT_REFERENCE_HEIGHT * percent / 100`.
    /// UNIT: percent; raw config value, sanitized by `sanitize_text_font_scale_percent` (`0` ->
    /// `125`, else `1..=1000`).
    /// Deliberately not in `DocKey`: styled lines are size-independent, only layout changes.
    pub font_scale_percent: u32,
    /// Whether the preview is a working page rather than a look: it scrolls when `scrollable_lines`
    /// exceeds `visible_lines`, keeps a line-number gutter and, when it scrolls, the scrollbar's
    /// room, and its text is selectable and copyable (`TextPreviewState` is built only when
    /// `full_mode`; see `src/ui/preview_window/load.rs::painted_text_media`).
    /// With it off there is no scrollbar, no gutter and no pointer response, and text the box cannot
    /// hold is reported by a bottom note (`src/text/text_preview/layout.rs::layout`).
    /// Not a config value: pinned -> `true`, hover -> `false` (`current_text_options`).
    pub full_mode: bool,
}

/// Vertical scrollbar inside a frame, in frame coordinates: `track` is the groove and `thumb` the
/// visible share. Both are `(left, top, right, bottom)` in pixels (`scrollbar_geometry`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ScrollBar {
    pub track: (i32, i32, i32, i32),
    pub thumb: (i32, i32, i32, i32),
}

/// One painted run of text: where it landed and the characters it shows. Kept on `FrameLine` so a
/// point maps back to a document place (`point_in_line`, `word_in`) and two frames' rows can be
/// compared (`the_same_runs`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FrameRun {
    /// Left edge, in frame coordinates.
    pub x: i32,
    pub width: i32,
    /// Characters the run shows; selection and word counts are measured in these.
    pub text: String,
    /// Per-character advance widths when one width per character does not describe the run:
    /// `Some` for a run with non-ASCII text whose advances GDI measured (fallback-face glyphs such as
    /// CJK can have widths of their own), `None` for ASCII-only runs (fast path) or failed
    /// measurement. `cell_edge` places a caret, press and selection wash from these instead of an
    /// even split of `width` (see `x_within_line`).
    pub advances: Option<std::sync::Arc<[i32]>>,
}

impl FrameRun {
    /// Left edge of character `offset` of this run, in frame coordinates (see `cell_edge`).
    fn edge(&self, offset: usize) -> i32 {
        super::layout::cell_edge(
            self.x,
            self.width,
            self.text.chars().count(),
            self.advances.as_deref(),
            offset,
        )
    }
}

/// One painted line (a wrapped row), in frame coordinates.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FrameLine {
    pub top: i32,
    pub height: i32,
    pub runs: Vec<FrameRun>,
    /// Left edge of the column this row's text starts in: past the gutter and past the line's own
    /// indent (`src/text/text_preview/layout.rs::text_left`). Where a place with no run to measure
    /// stands, e.g. a caret at the start of an empty line (see `x_within_line`).
    pub left: i32,
    /// `(document line, character offset)` this row starts at; wrapped rows of one document line
    /// carry increasing offsets (`wrap_line`). Maps a frame point back to the document (`position_in`,
    /// `word_in`, `line_in`, `caret_rect`) and keys the row match in `the_shift_of`.
    /// GOTCHA: the bottom "… N more lines" note row has source `(first_line + emitted, 0)` — the
    /// next unplaced line, not a painted part (`own_line == false` in layout).
    pub source: (usize, usize),
}

/// A reader's selection in document coordinates: `anchor` where the drag started and `caret` where
/// it is now, both `(document line, character)` (`UNIT: char offsets, not bytes`).
///
/// WHY document places rather than frame rows: a page redrawn (scrolled, resized, rewrapped) draws
/// the same text elsewhere; `keep_text_place` (`src/ui/preview_window/pin_install.rs`) carries the
/// selection across a box change unchanged, and `text_of_lines` copies from document lines.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Selection {
    pub anchor: (usize, usize),
    pub caret: (usize, usize),
}

impl Selection {
    /// The selection ends in reading order (`min`, `max`), so a backward drag yields the same range
    /// as the same drag run forward.
    pub fn ordered(self) -> ((usize, usize), (usize, usize)) {
        if self.anchor <= self.caret {
            (self.anchor, self.caret)
        } else {
            (self.caret, self.anchor)
        }
    }

    pub fn is_empty(self) -> bool {
        self.anchor == self.caret
    }
}

/// A pinned page's caret mark: the document character a vertical bar stands before, and whether the
/// bar is drawn now.
///
/// WHY over the frame, not in it: a selection is a wash painted into the frame pixels, but the caret
/// is a mark drawn over the composited frame (`paint_text_caret`, `src/text/pin_chrome/page_marks.rs`)
/// and toggles on the blink interval (`text_find::caret_blink`: `GetCaretBlinkTime`, 530 ms
/// fallback) unless a selection draws it solid. Redrawing the frame per phase would restyle and
/// repaint a screenful twice a blink; the place travels beside the frame
/// (`TextPreviewState::lines` -> `caret_rect`) and only a phase change asks for a repaint.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TextCaret {
    /// Document place the bar stands before, measured like `Selection`'s ends: drawn at the left edge
    /// of that character, or the right edge of the line where `at` is the line's end (`caret_rect`).
    pub at: (usize, usize),
    /// Whether the bar is drawn now: always `true` at a selection's focus end, else the blink's lit
    /// half (`caret_mark` in `src/ui/preview_window/text_caret.rs`).
    pub lit: bool,
}

/// Every find-bar match in the document and the current one: painted into the frame, beneath the
/// reader's own selection where they overlap (`RunMark` precedence in
/// `src/text/text_preview/layout.rs`).
///
/// Owned, not borrowed: `FindState::highlights` (`src/ui/preview_window/media_types.rs`) clones the
/// matches so the page-state lock is released before layout/paint, and returns `None` unless the bar
/// is open with at least one match. A list rather than a range because the frame paints only the
/// on-screen part of a document-wide search.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct FindHighlights {
    pub matches: Vec<Selection>,
    /// Index into `matches` of the reader's current match; painted in the solid find colour while
    /// other matches get a washed colour, so the find bar card's count can be read off the page too
    /// (`pin_chrome::find_bar_count_text`).
    pub current: Option<usize>,
}

/// One painted text preview: pixels, layout numbers, scrollbar and painted rows.
#[derive(Clone)]
pub struct TextFrame {
    /// Opaque BGRA, top-down, `width * height * 4` bytes (`DibSurface::pixels`).
    pub pixels: Vec<u8>,
    pub width: u32,
    pub height: u32,
    /// Document line the frame starts at after layout clamping/pull-back (`LaidOut::first_line`).
    pub first_line: usize,
    /// Document lines the frame shows (`LaidOut::visible_lines`): a wrapped document line counts
    /// once, and a bottom note row counts zero.
    pub visible_lines: usize,
    /// Reachable document lines: `min(total_lines, MAX_DOC_LINES)` (`TextDoc::scrollable_lines`);
    /// the range the scrollbar maps and the bound on scroll position.
    pub scrollable_lines: usize,
    /// `scrollbar_geometry` result: `Some` when `options.full_mode`, when
    /// `scrollable_lines > visible_lines`, and when `visible_lines > 0` — the case in which the
    /// preview scrolls; layout then keeps `metrics.scrollbar_space()` clear.
    pub scrollbar: Option<ScrollBar>,
    /// Painted rows in frame coordinates, including a bottom note row when layout added one.
    pub lines: Vec<FrameLine>,
}

/// Frame-space rect of the caret bar for document place `caret`, or `None` when `caret` is not on a
/// row this frame painted.
///
/// WHY `None`: `caret` is a document place and a frame is one screenful, so a caret scrolled off the
/// top or bottom has nothing to draw (a bar at the frame edge would be wrong). Wrapped rows: matches
/// the row whose `[source.1, source.1 + painted_text_characters(row))` contains the character;
/// the document line's end matches its last row via the `or_else` branch (`FrameLine::source`).
///
/// CONTRACT: `top..top+height` is the painted row's; `left`/`right` come from `x_within_line` at the
/// character offset — measured per-character advance when the run has `advances`, else the run's
/// even split (min 1), the same `cell_edge` geometry `point_in_line` measures a press with.
pub fn caret_rect(lines: &[FrameLine], caret: (usize, usize)) -> Option<RECT> {
    let (line, character) = caret;
    let painted = lines
        .iter()
        .filter(|painted| painted.source.0 == line)
        .find(|painted| {
            let start = painted.source.1;
            let end = start + painted_text_characters(painted);
            character >= start && character < end
        })
        .or_else(|| {
            // The document line's end is past every row's character range: match its last row
            // (`max_by_key(source.1)`) when `character` equals that row's start + count; then
            // `x_within_line` places it at the row's last run's right edge.
            lines
                .iter()
                .filter(|painted| painted.source.0 == line)
                .max_by_key(|painted| painted.source.1)
                .filter(|painted| painted.source.1 + painted_text_characters(painted) == character)
        })?;

    let (x, advance) = x_within_line(painted, character.saturating_sub(painted.source.1));

    Some(RECT {
        left: x,
        top: painted.top,
        right: x + advance.max(1),
        bottom: painted.top + painted.height,
    })
}

/// Characters one painted row shows (sum of run lengths); defines a wrapped row's character range
/// for `caret_rect` (see `FrameLine::source`).
fn painted_text_characters(line: &FrameLine) -> usize {
    line.runs.iter().map(|run| run.text.chars().count()).sum()
}

/// Left edge and width of character `offset` in a painted row, in frame coordinates.
///
/// CONTRACT: inside the row, `(run.edge(within), run.edge(within + 1) - run.edge(within))`, with
/// the width floored at 1. An `offset` at or past the row's character count means the end of the
/// line: the last run's
/// right edge and its last character's width (1 for an empty run), so a caret there is as wide as
/// the text it stands after. A row with no runs gives `(line.left, 1)` — an empty line's caret is
/// in the text column, not over the gutter (see `FrameLine::left`).
///
/// Edges come from `FrameRun::edge` -> `super::layout::cell_edge`: measured per-character advances
/// when `FrameRun::advances` is `Some` (fallback-face glyphs such as CJK), else an even split of the
/// run's width.
fn x_within_line(line: &FrameLine, offset: usize) -> (i32, i32) {
    let mut before = 0usize;

    for run in &line.runs {
        let count = run.text.chars().count();
        if count == 0 {
            continue;
        }

        if offset < before + count {
            let within = offset - before;
            let width = run.edge(within + 1) - run.edge(within);
            return (run.edge(within), width.max(1));
        }
        before += count;
    }

    // Past the last run: the end of the line, at the last run's right edge with its last character's
    // width. No runs at all: an empty line is inside the text column, not the gutter
    // (`FrameLine::left`).
    match line.runs.last() {
        Some(run) => {
            let count = run.text.chars().count();
            (
                run.edge(count),
                if count == 0 {
                    1
                } else {
                    (run.edge(count) - run.edge(count - 1)).max(1)
                },
            )
        }
        None => (line.left, 1),
    }
}

/// Painted row nearest `y` by its vertical midpoint; ties keep the earlier row.
fn nearest_line(lines: &[FrameLine], y: i32) -> Option<(usize, &FrameLine)> {
    lines.iter().enumerate().min_by_key(|(_, line)| {
        let middle = line.top + line.height / 2;
        (middle - y).abs()
    })
}

/// Where `x` falls in one painted row, as `(caret_boundary, character_cell)`, both offsets within
/// the row.
///
/// `caret_boundary` is the character boundary nearest `x` across the row's non-empty runs (the caret
/// a press places); `character_cell` is the character whose cell `x` is in (the character `word_in`
/// takes around). In a cell's right half the boundary is after the character while `character_cell`
/// stays on it. `character_cell` is clamped to the last character even past the row's end; an empty
/// row returns `(0, 0)`.
///
/// Uses each run's own edges (`FrameRun::advances`), so a press on a fallback-face glyph (CJK beside
/// Latin) lands on the glyph it is over, not pixels along it.
fn point_in_line(line: &FrameLine, x: i32) -> (usize, usize) {
    let mut characters = 0usize;
    let mut caret = 0usize;
    let mut character = 0usize;
    let mut closest_distance = i32::MAX;

    for run in &line.runs {
        let count = run.text.chars().count();
        if count == 0 {
            continue;
        }

        let (boundary, cell) = cell_in_run(run, count, x);
        let edge = run.edge(boundary);
        let distance = (edge - x).abs();
        if distance < closest_distance {
            closest_distance = distance;
            caret = characters + boundary;
            character = characters + cell;
        }
        characters += count;
    }

    (caret, character)
}

/// `(boundary, cell)` for one painted run: `boundary` is the character boundary nearest `x`, `cell`
/// the character whose cell `x` is in, clamped to `count - 1` (past the end it reports the last
/// character); `boundary` may be `count`.
///
/// Same arithmetic for a one-cell-per-character run and one carrying measured advances
/// (`FrameRun::advances`). Bisection over `run.edge` because edges are monotonic non-decreasing, so
/// one huge run (a minified file's line) costs `O(log count)` per press, not a scan.
fn cell_in_run(run: &FrameRun, count: usize, x: i32) -> (usize, usize) {
    // Largest `m` in `0..=count` with `edge(m) <= x`: the cell `x` is in, or `count` when `x` is
    // past every character's left edge.
    let (mut low, mut high) = (0usize, count);
    while low < high {
        let middle = (low + high).div_ceil(2);
        if run.edge(middle) <= x {
            low = middle;
        } else {
            high = middle - 1;
        }
    }
    let cell = low;

    // Nearest boundary: the near edge of the cell `x` is in, or its far edge when `x` is at/past the
    // cell's midpoint (ties go to the far edge, matching the even-split rounding); past the last
    // cell, `count`.
    let boundary = if cell < count {
        let left = run.edge(cell);
        let right = run.edge(cell + 1);
        if x - left < right - x {
            cell
        } else {
            cell + 1
        }
    } else {
        count
    };

    (boundary, cell.min(count - 1))
}

/// Document place under frame point `(x, y)`: `(document line, character)`.
///
/// Picks the row nearest `y` by midpoint (`nearest_line`; ties go to the earlier row), then `x`'s
/// caret boundary in it (`point_in_line(...).0`), clamped to the row's start/end when `x` is past
/// either edge — a drag off the text keeps the nearest line and end. `(0, 0)` when `lines` is empty.
/// A wrapped tail maps through `FrameLine::source` to the document character drawn under the point.
pub fn position_in(lines: &[FrameLine], x: i32, y: i32) -> (usize, usize) {
    let Some((_, line)) = nearest_line(lines, y) else {
        return (0, 0);
    };

    (line.source.0, line.source.1 + point_in_line(line, x).0)
}

/// Character class a double press takes a run of: `Word` (`is_word_character`), `Space`
/// (`char::is_whitespace`) or `Other`. Contiguous same-kind characters form one run, so a double
/// press takes `->` or `==` whole rather than one mark at a time. Shared by `word_in` and `run_at`.
#[derive(Clone, Copy, PartialEq, Eq)]
enum RunKind {
    Word,
    Space,
    Other,
}

fn run_kind(character: char) -> RunKind {
    if is_word_character(character) {
        RunKind::Word
    } else if character.is_whitespace() {
        RunKind::Space
    } else {
        RunKind::Other
    }
}

/// Word rule: `char::is_alphanumeric() || '_'` — exactly what `run_kind` calls `Word`. Shared by
/// double-press/word selection (`run_kind`, `word_in`, `run_at`), whole-word find
/// (`word_boundaries_hold` in `src/text/text_preview/document.rs`) and `Ctrl`+arrow word motion
/// (`word_left`/`word_right` in `super::caret` and `src/ui/preview_window/text_find_field.rs`).
pub fn is_word_character(character: char) -> bool {
    character.is_alphanumeric() || character == '_'
}

/// Byte range `(start, end)` of the run a double press at byte index `at` takes in `text`.
///
/// Same `RunKind` rule as `word_in` over painted rows, applied to a plain string (the find bar's
/// query): contiguous same-kind characters are one run, so `->` is taken whole. `at` must be on a
/// char boundary; `at >= text.len()` or an off-boundary index returns `(text.len(), text.len())`.
pub fn run_at(text: &str, at: usize) -> (usize, usize) {
    let Some(character) = text.get(at..).and_then(|tail| tail.chars().next()) else {
        return (text.len(), text.len());
    };

    let kind = run_kind(character);
    let start = text[..at]
        .char_indices()
        .rev()
        .take_while(|(_, before)| run_kind(*before) == kind)
        .last()
        .map_or(at, |(before, _)| before);
    let end = text[at..]
        .char_indices()
        .take_while(|(_, after)| run_kind(*after) == kind)
        .map(|(after, character)| at + after + character.len_utf8())
        .last()
        .unwrap_or(at);

    (start, end)
}

/// Range a double press at frame point `(x, y)` selects: the `RunKind` run of the character under
/// the point (`point_in_line(...).1`, not the caret boundary), so a press in the right half of a
/// glyph still takes that glyph's word. Runs are flattened across the row, so style splits do not
/// split a word.
///
/// Returns document coordinates `(row.source.0, row.source.1 + offset)`. A point past the row's end
/// uses the last character (`point_in_line` clamps). An empty row (no characters) returns an empty
/// selection at `row.source`; no rows at all returns `(0, 0)`.
pub fn word_in(lines: &[FrameLine], x: i32, y: i32) -> Selection {
    let Some((_, line)) = nearest_line(lines, y) else {
        return Selection {
            anchor: (0, 0),
            caret: (0, 0),
        };
    };

    let (_, at) = point_in_line(line, x);
    let characters: Vec<char> = line.runs.iter().flat_map(|run| run.text.chars()).collect();
    let Some(&character) = characters.get(at) else {
        return Selection {
            anchor: line.source,
            caret: line.source,
        };
    };

    let kind = run_kind(character);
    let before = characters[..at]
        .iter()
        .rev()
        .take_while(|character| run_kind(**character) == kind)
        .count();
    let after = characters[at + 1..]
        .iter()
        .take_while(|character| run_kind(**character) == kind)
        .count();

    Selection {
        anchor: (line.source.0, line.source.1 + at - before),
        caret: (line.source.0, line.source.1 + at + 1 + after),
    }
}

/// Selection a third press at `y` makes: the whole document line the nearest row belongs to, from
/// `(line, 0)` to `(line + 1, 0)`.
///
/// WHY the document line, not the row: a wrapped document line is several rows but one line
/// (`FrameLine::source`). `(line + 1, 0)` includes the line break, so a copy pastes back as its own
/// line, but paints nothing: `selected_part` washes only the line's own runs, not the next line. For
/// the document's last line `text_of_lines` clamps the end to that line's text. No rows -> `(0, 0)`.
pub fn line_in(lines: &[FrameLine], y: i32) -> Selection {
    let Some((_, line)) = nearest_line(lines, y) else {
        return Selection {
            anchor: (0, 0),
            caret: (0, 0),
        };
    };

    Selection {
        anchor: (line.source.0, 0),
        caret: (line.source.0 + 1, 0),
    }
}

/// Grows a double-press word selection `word` to the `RunKind` run the drag is over at `(x, y)`.
///
/// CONTRACT: takes whole runs, never single characters, so a hand still inside the word leaves it
/// unchanged where a character drag would cut it down. Let `(start, end) = word.ordered()`,
/// `at = position_in(x, y)` and `(before, after) = word_in(x, y).ordered()`. If `at >= end`, anchor
/// stays at `start` and caret = `after.max(end)` (extends forward; a hand in the gap between words
/// selects the gap up to where the next word begins, a hand in another word takes that word whole).
/// If `at <= start`, anchor stays at `end` and caret = `before.min(start)` (extends back). Inside the
/// word it returns the ordered word unchanged (`anchor = start`, `caret = end`).
///
/// An empty `word` (empty row: `word_in` returns `row.source` twice) still anchors there and extends
/// to the hand's run; no rows -> `(0, 0)` both.
pub fn extend_word_selection(lines: &[FrameLine], word: Selection, x: i32, y: i32) -> Selection {
    let (start, end) = word.ordered();
    let (before, after) = word_in(lines, x, y).ordered();
    let at = position_in(lines, x, y);

    if at >= end {
        Selection {
            anchor: start,
            caret: after.max(end),
        }
    } else if at <= start {
        Selection {
            anchor: end,
            caret: before.min(start),
        }
    } else {
        Selection {
            anchor: start,
            caret: end,
        }
    }
}

/// Test-only count of `render_scrolled_from` calls (fresh and shifted frames): a key press that only
/// moves the caret on an already-drawn page must not increment it (see `render_scrolled`).
#[cfg(test)]
static FRAME_RENDERS: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);

/// Number of frames rendered so far (see `FRAME_RENDERS`).
#[cfg(test)]
pub(crate) fn frame_render_count() -> u64 {
    FRAME_RENDERS.load(std::sync::atomic::Ordering::Relaxed)
}

/// Test-only count of frames shifted from the on-screen frame instead of painted afresh (see
/// `PaintedFrame`, `the_shift_of`): the clock-free half of a scroll's cost a test can assert.
#[cfg(test)]
static SHIFTED_FRAMES: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);

/// Number of frames shifted so far (see `SHIFTED_FRAMES`).
#[cfg(test)]
pub(crate) fn shifted_frame_count() -> u64 {
    SHIFTED_FRAMES.load(std::sync::atomic::Ordering::Relaxed)
}

/// Size `(width, height)` the preview of `path` wants inside `max_width` x `max_height`.
///
/// The box hugs the layout's content (a two-line file gets a two-line window) and is clamped to the
/// offered maximum, so the preview is never clipped. Returns `None` when the document has nothing to
/// show (empty, binary or unreadable: `document` -> `build_document`), when the theme fails to load,
/// or when GDI DC/metrics creation fails; callers then drop the preview instead of opening an empty
/// page. `screen_height` and `options.font_scale_percent` feed
/// `TextMetrics::for_screen_height`; `options.full_mode` selects the gutter/note rules in `layout`
/// (scrollbar space is 0 here).
pub fn measure(
    path: &Path,
    max_width: u32,
    max_height: u32,
    screen_height: u32,
    options: TextPreviewOptions,
) -> Option<(u32, u32)> {
    let document = document(path, options)?;
    let theme = text_theme::loaded(options.theme)?;

    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }

    let result = TextMetrics::for_screen_height(dc, screen_height, options.font_scale_percent).map(
        |metrics| {
            let laid_out = layout(
                &document,
                theme,
                &metrics,
                0,
                max_width,
                max_height,
                0,
                options.full_mode,
            );
            (laid_out.width, laid_out.height)
        },
    );

    unsafe {
        let _ = DeleteDC(dc);
    }

    result
}

/// Paints the preview of `path` at scroll position `first_line`: pixels, scrollbar and layout
/// numbers describing where the preview is.
///
/// `first_line` is a request: layout clamps it into the scrollable range and pulls it back when the
/// document is nearly over so the frame is full (`pulled_back_first_line`), and a preview that fits
/// is always at line 0. `TextFrame::first_line` is what was actually painted.
///
/// CONTRACT: `None` on a zero-sized box, empty/unreadable document, missing theme, or GDI
/// surface/metrics failure. `selection` is painted into the pixels; `find` is painted beneath it
/// where they overlap (`RunMark`).
///
/// WHY no painted-frame cache: of the three things here (parsed document, styled windows, painted
/// frame) a frame is the dearest to hold and the cheapest to rebuild; the document is kept in
/// `DOCUMENTS` and styled windows in `CachedDocument::windows` (`WindowCache`,
/// `src/text/text_preview/document.rs`), so a second hover pays a layout instead of a parse.
#[allow(clippy::too_many_arguments)] // Clippy: path, box, options and the two overlays (selection, find) are one frame request.
pub fn render_scrolled(
    path: &Path,
    first_line: usize,
    width: u32,
    height: u32,
    screen_height: u32,
    options: TextPreviewOptions,
    selection: Option<Selection>,
    find: Option<FindHighlights>,
) -> Option<TextFrame> {
    if width == 0 || height == 0 {
        return None;
    }

    render_scrolled_from(
        document(path, options)?,
        None,
        first_line,
        width,
        height,
        screen_height,
        options,
        selection,
        find,
    )
}

/// Same frame as `render_scrolled` for a page already on screen: uses the held document rather than
/// stat-ing the file (`document_held`, falling back to `document` only on a cache miss).
///
/// WHY: a scroll, caret move or selection drag re-lays out the same box on every key repeat; the
/// stat is paid on fresh draws (`render_scrolled` -> `document`: page load, config change, box
/// relayout), so a file changed under a page is seen at the next fresh draw, not on caret moves.
///
/// `previous` is the on-screen frame; when `the_shift_of` accepts it only the incoming rows are
/// painted. `None` on the same conditions as `render_scrolled`.
#[allow(clippy::too_many_arguments)] // Clippy: previous, path, box, options and the two overlays are one frame request.
pub fn render_scrolled_held(
    previous: Option<PaintedFrame<'_>>,
    path: &Path,
    first_line: usize,
    width: u32,
    height: u32,
    screen_height: u32,
    options: TextPreviewOptions,
    selection: Option<Selection>,
    find: Option<FindHighlights>,
) -> Option<TextFrame> {
    if width == 0 || height == 0 {
        return None;
    }

    render_scrolled_from(
        document_held(path, options).or_else(|| document(path, options))?,
        previous,
        first_line,
        width,
        height,
        screen_height,
        options,
        selection,
        find,
    )
}

/// On-screen frame handed to `render_scrolled_held` so a one/two-row scroll shifts existing pixels
/// (`copy_the_rows_on_screen`) and repaints only the incoming band (`the_shift_of`) instead of
/// repainting every run of a screenful.
///
/// A borrow of the on-screen frame, not a copy (a screenful is over a megabyte); built by
/// `scroll_text_preview` (`src/ui/preview_window/pointer.rs`) and by tests with synthetic frames.
pub struct PaintedFrame<'a> {
    /// Frame pixels as `TextFrame::pixels`: opaque BGRA, `width * height * 4` bytes; `the_shift_of`
    /// checks the length.
    pub pixels: &'a [u8],
    pub width: u32,
    pub height: u32,
    /// Document line the frame starts at (mirrors `TextFrame::first_line`). GOTCHA: `the_shift_of`
    /// matches rows by `lines[].source` and `top`, not by this field.
    pub first_line: usize,
    /// Painted rows the frame was drawn with; row matching in `the_shift_of` keys on `source`
    /// (`(document line, first char)`) and compares `height` and runs.
    pub lines: &'a [FrameLine],
    /// The two things painted into the frame pixels that `lines` does not carry (`find` is painted
    /// under `selection`). A change in either alters pixels outside the incoming band, so
    /// `the_shift_of` refuses a shift unless both equal the new render's values.
    pub selection: Option<Selection>,
    pub find: Option<FindHighlights>,
}

/// Shared body of `render_scrolled` and `render_scrolled_held`: lays out and paints a frame from a
/// document already in hand. Callers differ in the document source (fresh vs held) and `previous`
/// (`None` vs on-screen frame to shift from).
#[allow(clippy::too_many_arguments)] // Clippy: document, previous, box, options and overlays are one frame request.
fn render_scrolled_from(
    document: std::sync::Arc<super::document::CachedDocument>,
    previous: Option<PaintedFrame<'_>>,
    first_line: usize,
    width: u32,
    height: u32,
    screen_height: u32,
    options: TextPreviewOptions,
    selection: Option<Selection>,
    find: Option<FindHighlights>,
) -> Option<TextFrame> {
    #[cfg(test)]
    FRAME_RENDERS.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    let theme = text_theme::loaded(options.theme)?;

    let surface = DibSurface::create(width, height)?;
    let metrics =
        TextMetrics::for_screen_height(surface.dc, screen_height, options.font_scale_percent)?;
    let scrollable_lines = document.doc.scrollable_lines();

    // ORDER: layout once without scrollbar room to learn `visible_lines`, decide `scrollable`, then
    // re-lay out with `metrics.scrollbar_space()` kept clear only when a scrollbar exists. The bar's
    // presence depends on the lines that fit, which the first layout answers.
    let mut laid_out = layout(
        &document,
        theme,
        &metrics,
        first_line,
        width,
        height,
        0,
        options.full_mode,
    );
    let scrollable = options.full_mode && scrollable_lines > laid_out.visible_lines;
    if scrollable {
        laid_out = layout(
            &document,
            theme,
            &metrics,
            first_line,
            width,
            height,
            metrics.scrollbar_space(),
            options.full_mode,
        );
    }

    let scrollbar = if scrollable {
        scrollbar_geometry(
            width as i32,
            height as i32,
            &metrics,
            laid_out.first_line,
            laid_out.visible_lines,
            scrollable_lines,
        )
    } else {
        None
    };

    // Shifted-frame fast path: a page moved a line or two is the on-screen frame with its rows
    // copied (`copy_the_rows_on_screen`) and only the incoming band painted — the commonest cost of
    // a held arrow or caret move on a pinned page; painting every run of a screenful again dominated
    // a press's cost (see `PaintedFrame`, `the_shift_of`, `MOST_ROWS_A_FRAME_IS_SHIFTED`).
    let painted_on_screen = previous.as_ref().map(|previous| PaintedFrame {
        pixels: previous.pixels,
        width: previous.width,
        height: previous.height,
        first_line: previous.first_line,
        lines: previous.lines,
        selection: previous.selection,
        find: previous.find.clone(),
    });
    let shifted = painted_on_screen.and_then(|previous| {
        the_shift_of(previous, &laid_out, selection, find.as_ref(), width, height)
    });

    let damage = match shifted {
        Some((moved, content_top, content_bottom, damage)) => {
            #[cfg(test)]
            SHIFTED_FRAMES.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
            copy_the_rows_on_screen(
                &surface,
                previous.as_ref()?.pixels,
                moved,
                content_top,
                content_bottom,
            );
            Some(damage)
        }
        None => None,
    };

    unsafe {
        paint(
            &surface,
            &laid_out,
            theme,
            &metrics,
            scrollbar.as_ref(),
            selection,
            find.as_ref(),
            damage,
        );
    }

    let lines = laid_out
        .lines
        .iter()
        .map(|line| FrameLine {
            top: line.top,
            height: line.height,
            left: line.left,
            source: line.source,
            runs: line
                .runs
                .iter()
                .map(|run| FrameRun {
                    x: run.x,
                    width: run.width,
                    text: run.text.clone(),
                    advances: run.advances.clone(),
                })
                .collect(),
        })
        .collect();

    let frame = TextFrame {
        pixels: surface.pixels(),
        width,
        height,
        first_line: laid_out.first_line,
        visible_lines: laid_out.visible_lines,
        scrollable_lines,
        scrollbar,
        lines,
    };

    Some(frame)
}

/// Maximum row distance the frame on screen may move and still be treated as the same frame
/// shifted, in rows. A caret hitting a page edge scrolls by a row or three and a wheel notch a few
/// more; past 120 rows (or when the page is not the same page at all) the whole frame is painted
/// afresh. The bound keeps a shift a band of incoming rows rather than nearly a whole screenful.
const MOST_ROWS_A_FRAME_IS_SHIFTED: i32 = 120;

/// Computes how far the on-screen frame `previous` must move to be the frame just laid out, and the
/// band that then needs repainting.
///
/// CONTRACT: `Some((rows_moved, content_top, content_bottom, (damage_top, damage_bottom)))`, where
/// `rows_moved = new_row.top - old_row.top` (negative = scrolled forward), `content_top` is the new
/// first row's top, `content_bottom` the new last row's bottom, and the damage band is the incoming
/// rows plus the margin on that side of the frame.
///
/// Returns `None` (paint the whole frame) when the width/height differ, `previous.pixels` is not
/// `width * height * 4` bytes, `selection` or `find` differ, either frame repeats a `source` pair,
/// a shared row differs in `height` or runs (`the_same_runs`), shared rows disagree on the shift,
/// nothing is shared, the shift is 0 or exceeds `MOST_ROWS_A_FRAME_IS_SHIFTED` or the content band
/// height, or the first-row top / last-row bottom differ (margin or bottom room changed).
fn the_shift_of(
    previous: PaintedFrame<'_>,
    laid_out: &super::layout::LaidOut,
    selection: Option<Selection>,
    find: Option<&FindHighlights>,
    width: u32,
    height: u32,
) -> Option<(i32, i32, i32, (i32, i32))> {
    if previous.width != width || previous.height != height {
        return None;
    }
    if previous.pixels.len() != width as usize * height as usize * 4 {
        return None;
    }
    if previous.selection != selection || previous.find.as_ref() != find {
        return None;
    }

    // Rows are matched by their `source` pair; a repeated pair makes that match ambiguous (the wrong
    // row could be moved), so refuse the shift and paint the whole frame.
    if has_a_repeated_source(previous.lines) || has_a_repeated_source_in(&laid_out.lines) {
        return None;
    }

    let mut moved = None;
    let mut shared = 0usize;
    for line in &laid_out.lines {
        let Some(old) = previous.lines.iter().find(|old| old.source == line.source) else {
            continue;
        };

        if old.height != line.height || !the_same_runs(&old.runs, &line.runs) {
            return None;
        }

        let step = line.top - old.top;
        if moved.is_some_and(|moved| moved != step) {
            return None;
        }
        moved = Some(step);
        shared += 1;
    }

    let moved = moved?;
    // INVARIANT: the rows above and below the text stand still and only the text scrolls between
    // them (the page is read through its margin rather than dragged with it, and a frame short
    // enough to leave bottom room leaves the same room after a scroll). Both frames must agree on
    // `content_top` (top margin) and `content_bottom` (last row's bottom), or paint in full.
    let content_top = laid_out.lines.first().map(|line| line.top)?;
    let content_bottom = laid_out.lines.last().map(|line| line.top + line.height)?;
    let previous_top = previous.lines.first().map(|line| line.top)?;
    let previous_bottom = previous.lines.last().map(|line| line.top + line.height)?;
    if content_top != previous_top || content_bottom != previous_bottom {
        return None;
    }

    // No shared rows, zero shift (repainted for something other than a scroll), or too large a
    // shift: paint the whole frame.
    if shared == 0 || moved == 0 || moved.abs() > MOST_ROWS_A_FRAME_IS_SHIFTED {
        return None;
    }
    // A shift at least as tall as the content band leaves no surviving row to copy, so paint the
    // whole frame.
    if moved >= content_bottom - content_top || moved <= content_top - content_bottom {
        return None;
    }

    // Incoming-row band, extended to the frame edge on the side that gained rows: `moved > 0` puts
    // new rows at the top (`0..content_top + moved`), `moved < 0` puts them at the bottom
    // (`content_bottom + moved..height`).
    let damage = if moved > 0 {
        (0, content_top + moved)
    } else {
        (content_bottom + moved, height as i32)
    };

    Some((moved, content_top, content_bottom, damage))
}

fn has_a_repeated_source(lines: &[FrameLine]) -> bool {
    lines.iter().enumerate().any(|(index, line)| {
        lines[..index]
            .iter()
            .any(|earlier| earlier.source == line.source)
    })
}

fn has_a_repeated_source_in(lines: &[super::layout::LaidLine]) -> bool {
    lines.iter().enumerate().any(|(index, line)| {
        lines[..index]
            .iter()
            .any(|earlier| earlier.source == line.source)
    })
}

/// Whether an on-screen row's `FrameRun`s equal a newly laid-out `LaidRun` row: same run count,
/// `x`, `width`, `text` and per-character `advances` (both `None`, or equal via `Arc::ptr_eq` fast
/// path / slice equality).
fn the_same_runs(old: &[FrameRun], new: &[super::layout::LaidRun]) -> bool {
    old.len() == new.len()
        && old.iter().zip(new).all(|(old, new)| {
            old.x == new.x
                && old.width == new.width
                && old.text == new.text
                && match (&old.advances, &new.advances) {
                    (None, None) => true,
                    // `character_advances` caches per thread (`text_paint`), so a same-thread relayout
                    // usually returns the same `Arc` (`ptr_eq` fast path); value equality covers a
                    // cache miss or another thread.
                    (Some(old), Some(new)) => Arc::ptr_eq(old, new) || old == new,
                    _ => false,
                }
        })
}

/// Copies the surviving rows of the on-screen frame (`previous`) into the new `surface`, shifted by
/// `moved` rows (`the_shift_of`), leaving the incoming band untouched for `paint` (via `damage`) to
/// fill. Returns without copying when `rows <= 0`.
///
/// INVARIANT: the margin above the text (`0..content_top`) and the room below it
/// (`content_bottom..height`) are the same rows on both frames and copied in place; only the text
/// rows between them move. `moved = new_top - old_top`: negative = scrolled forward, old rows move
/// up; positive = scrolled back, old rows move down. `surface` and `previous` must share `width`,
/// `height` and `width * height * 4` bytes (`the_shift_of` enforces this before calling).
fn copy_the_rows_on_screen(
    surface: &DibSurface,
    previous: &[u8],
    moved: i32,
    content_top: i32,
    content_bottom: i32,
) {
    let width = surface.width as usize;
    let height = surface.height as i32;
    let stride = width * 4;
    let rows = content_bottom - content_top - moved.abs();
    if rows <= 0 {
        return;
    }

    let destination =
        unsafe { std::slice::from_raw_parts_mut(surface.bits(), stride * height as usize) };
    let mut copy = |from: i32, to: i32, rows: i32| {
        for row in 0..rows {
            let source = (from + row) as usize * stride;
            let destination_row = (to + row) as usize * stride;
            destination[destination_row..destination_row + stride]
                .copy_from_slice(&previous[source..source + stride]);
        }
    };

    // Where surviving rows come from and go to: `moved < 0` is a page scrolled forward, old rows
    // move up under the reader (source below -> destination above); `moved > 0` moves them down.
    let (source_first, destination_first) = if moved >= 0 {
        (content_top, content_top + moved)
    } else {
        (content_top - moved, content_top)
    };

    // INVARIANT: the top margin and bottom room are identical rows on both frames; copy in place.
    copy(0, 0, content_top);
    copy(content_bottom, content_bottom, height - content_bottom);
    copy(source_first, destination_first, rows);
}
