//! Text page layout and painting: wraps styled document lines into the box, computes scrollbar
//! geometry, and paints the frame into a BGRA `DibSurface`.
//!
//! CONTRACT: `layout` returns `LaidOut` (rows, content width/height, `first_line`,
//! `visible_lines`, `gutter`); `paint` renders a `LaidOut` into a `DibSurface`. Callers are
//! `src/text/text_preview/frame.rs::{measure, render_scrolled_from}`, which publish the result as
//! `TextFrame` (pixels plus painted `FrameLine` entries used for hit-testing and selections).
//!
//! INVARIANT: no horizontal scroll — `wrap_line` wraps any line wider than the text column — and
//! styling is bounded to a window sized from the box (`lay_out_body` -> `styled_window`); syntax
//! highlighting may re-parse from its prior checkpoint but only the window's lines are kept.

use super::document::{styled_window, CachedDocument, DocLine, LineBlock};
use super::frame::{FindHighlights, ScrollBar, Selection};
use crate::text::text_paint::{
    blend, character_advances, fill_rect, luminance, plain_style, rgb, scaled, DibSurface,
    RunPainter, TextMetrics, TextStyle, BODY_LEVEL, SIZE_LEVELS,
};
use crate::text::text_theme::LoadedTheme;
use std::sync::Arc;
use windows::Win32::Foundation::RECT;

/// Minimum scrollbar thumb height. UNIT: logical px at scale 1.0 (`scaled` by `metrics.scale`,
/// then clamped to `track_height`).
const SCROLLBAR_MIN_THUMB_PIXELS: i32 = 24;
/// Minimum content width in body character cells (`body_advance * MIN_CONTENT_CHARS`), so narrow
/// files still measure wide enough for a window. UNIT: character cells at `BODY_LEVEL`.
const MIN_CONTENT_CHARS: i32 = 16;
/// Gap between the right-aligned line numbers and the text column. UNIT: logical px at scale 1.0
/// (`gutter_gap` scales it and floors at 1); added to `gutter_width` so digits never touch text.
const GUTTER_GAP_PIXELS: i32 = 8;

/// Width in px of the column a pinned document's own line numbers are drawn in: decimal digit count
/// of `lines.max(1)` times `metrics.advance[BODY_LEVEL].max(1)` plus `gutter_gap(metrics)`. Fixed
/// for the document so the text column does not shift when scrolling changes line 9 to line 10.
pub(super) fn gutter_width(lines: usize, metrics: &TextMetrics) -> i32 {
    let digits = lines.max(1).to_string().len() as i32;

    digits * metrics.advance[BODY_LEVEL as usize].max(1) + gutter_gap(metrics)
}

/// Scaled gutter gap in px: `scaled(GUTTER_GAP_PIXELS, metrics.scale).max(1)`.
fn gutter_gap(metrics: &TextMetrics) -> i32 {
    scaled(GUTTER_GAP_PIXELS, metrics.scale).max(1)
}
pub(super) struct LaidRun {
    pub(super) text: String,
    style: TextStyle,
    pub(super) x: i32,
    pub(super) width: i32,
    /// Per-character pixel widths for a non-ASCII run (`character_advances`); `None` for an ASCII
    /// run or a failed GDI measure (one cell per character, split evenly from `width`).
    ///
    /// CONTRACT: when `Some`, one entry per `char` and their sum equals `width`. Used by `cell_edge`
    /// to place run pieces and, via `src/text/text_preview/frame.rs::FrameRun::edge`, caret/press/
    /// selection positions.
    pub(super) advances: Option<Arc<[i32]>>,
}

impl LaidRun {
    /// Left edge of character `offset` in frame coordinates; delegates to `cell_edge`.
    fn edge(&self, offset: usize) -> i32 {
        cell_edge(
            self.x,
            self.width,
            self.text.chars().count(),
            self.advances.as_deref(),
            offset,
        )
    }
}

/// Left edge of character `offset` (clamped to `characters`) in a run at `x` that is `width` px
/// wide over `characters` chars.
///
/// CONTRACT: when `advances` has exactly `characters` entries (GDI-measured non-ASCII run, see
/// `character_advances`), returns `x + sum(advances[..offset])`; otherwise splits `width` evenly:
/// `x + round(offset * width / characters.max(1))`.
/// One implementation shared by painting (`LaidRun::edge`) and frame hit-testing/carets
/// (`src/text/text_preview/frame.rs::FrameRun::edge`) so both agree on character positions.
pub(super) fn cell_edge(
    x: i32,
    width: i32,
    characters: usize,
    advances: Option<&[i32]>,
    offset: usize,
) -> i32 {
    match advances.filter(|advances| advances.len() == characters) {
        Some(advances) => x + advances.iter().take(offset.min(characters)).sum::<i32>(),
        None => {
            let advance = width as f32 / characters.max(1) as f32;
            x + (offset.min(characters) as f32 * advance).round() as i32
        }
    }
}

pub(super) struct LaidLine {
    pub(super) runs: Vec<LaidRun>,
    pub(super) top: i32,
    pub(super) height: i32,
    /// Left edge of the column this row's text starts in: `text_left(line, metrics, padding + gutter)`
    /// (past gutter and line indent). Empty rows have no run to measure, so a caret at char 0 uses
    /// this edge (copied to `src/text/text_preview/frame.rs::FrameLine::left`).
    pub(super) left: i32,
    block: LineBlock,
    /// `(document_line, start_char)`: the document line this painted row belongs to and the
    /// character offset in it where the row's first run starts.
    /// CONTRACT: a wrapped document line produces several rows with distinct `start_char`; hit-testing
    /// maps a point back through this pair and selections are clamped per row (see `Selection` and
    /// `src/text/text_preview/frame.rs::position_in`).
    pub(super) source: (usize, usize),
    /// `true` for a document line, `false` for the overflow note at the bottom. Only `own_line` rows
    /// with `source.1 == 0` draw a line number (see `paint`).
    pub(super) own_line: bool,
}

pub(super) struct LaidOut {
    pub(super) lines: Vec<LaidLine>,
    pub(super) width: u32,
    pub(super) height: u32,
    /// Document line the frame starts at after pull-back (`layout`); may be earlier than requested.
    pub(super) first_line: usize,
    /// Document lines the frame shows (not painted rows: a wrapped line can add several rows).
    pub(super) visible_lines: usize,
    /// Gutter column width in px for line numbers; `0` when `full_mode` is false (a hover). See
    /// `gutter_width`.
    pub(super) gutter: i32,
}

/// Result of one `lay_out_body` pass: placed rows, next `y`, widest `content_right`, count of
/// document lines emitted, and whether the box filled up.
struct BodyLayout {
    lines: Vec<LaidLine>,
    y: i32,
    content_right: i32,
    emitted: usize,
    /// `true` when the next line/visual row exceeded the bottom edge (box full); `false` when the
    /// document ran out. `layout` pulls `first_line` back only when `!full` and `first_line > 0`.
    full: bool,
}

/// Lay the document out inside `box_width` x `box_height` starting at `first_line`; returns the
/// rows and content box (`LaidOut`).
///
/// CONTRACT: `first_line` indexes the frame's line space (`doc.scrollable_lines()` =
/// `total_lines().min(MAX_DOC_LINES)`; rendered Markdown counts renderer lines, not source lines),
/// is clamped to `scrollable_lines.saturating_sub(1)`, and is a request: when the body does not
/// fill the box (`!BodyLayout::full`, `first_line > 0`) it is pulled back via
/// `pulled_back_first_line` so earlier lines fill the last screenful.
/// INVARIANT: no horizontal scroll — `lay_out_body` -> `wrap_line` wraps at `right`, with
/// `scrollbar_space` px kept clear at the right edge for the scrollbar the caller will draw; only
/// a box-sized window (`wanted` rows) is requested from `styled_window` (highlighting may re-parse
/// from a prior checkpoint; keep only the window's lines).
/// `full_mode`: pinned page — reserves the line-number gutter (`gutter_width`), and `note_needed`
/// (`doc.read_truncated || (!full_mode && scrollable_lines > capacity)`) is appended only when it
/// fits above the bottom edge.
#[allow(clippy::too_many_arguments)] // WHY: document/theme/metrics plus five independent frame-request values.
pub(super) fn layout(
    document: &CachedDocument,
    theme: &LoadedTheme,
    metrics: &TextMetrics,
    first_line: usize,
    box_width: u32,
    box_height: u32,
    scrollbar_space: i32,
    full_mode: bool,
) -> LaidOut {
    let doc = &document.doc;
    let padding = metrics.padding;
    let scrollable_lines = doc.scrollable_lines();
    let min_line_height = metrics
        .line_height
        .iter()
        .copied()
        .min()
        .unwrap_or(1)
        .max(1);

    // Max document lines a frame of this height can show at `min_line_height`:
    // `floor(max(box_height.max(1) - 2 * padding, 0) / min_line_height)` clamped to
    // `1..=scrollable_lines.max(1)`. Feeds `note_needed` for non-scrolling hovers.
    let capacity = (((box_height.max(1) as i32 - padding * 2).max(0) / min_line_height) as usize)
        .max(1)
        .min(scrollable_lines.max(1));

    // Overflow note is needed when `doc.read_truncated` (read stopped at the byte cap, so scrolling
    // cannot reach the rest) or `!full_mode && scrollable_lines > capacity` (a hover has no
    // scrollbar).
    let note_needed = doc.read_truncated || (!full_mode && scrollable_lines > capacity);
    let note_height = if note_needed {
        metrics.line_height[BODY_LEVEL as usize]
    } else {
        0
    };

    // Gutter only on pinned pages (`full_mode`): the pin is where a reader works with a caret,
    // selection and find, so lines carry numbers for every document kind (source, prose, listing,
    // rendered Markdown); a hover spends no width on them. Width =
    // `gutter_width(scrollable_lines, metrics)`, fixed for the document so the text column does
    // not move between line 9 and line 10.
    let gutter = if full_mode {
        gutter_width(scrollable_lines, metrics)
    } else {
        0
    };

    // Clamp requested `first_line` to `0..=scrollable_lines.saturating_sub(1)`: a request past the
    // end lands on the last scrollable line, never an empty page.
    let mut first_line = first_line.min(scrollable_lines.saturating_sub(1));
    let mut body = lay_out_body(
        document,
        theme,
        metrics,
        first_line,
        (box_width, box_height),
        scrollbar_space,
        gutter,
        note_height,
    );

    // Pull `first_line` back when the body ended at the document's last line without filling the
    // box (`!body.full`): `pulled_back_first_line` walks document lines above `first_line` into the
    // remaining room `bottom - body.y`, and the layout is redone once at the new start.
    // WHY document lines, not box rows: a wrapped line takes several rows, so pulling back by row
    // count would mis-measure and could leave the document's end unreachable.
    if first_line > 0 && !body.full {
        let bottom = body_bottom(box_height, padding, note_height);
        let pulled_back = pulled_back_first_line(
            document,
            theme,
            metrics,
            first_line,
            box_width,
            scrollbar_space,
            gutter,
            bottom - body.y,
        );

        if pulled_back != first_line {
            first_line = pulled_back;
            body = lay_out_body(
                document,
                theme,
                metrics,
                first_line,
                (box_width, box_height),
                scrollbar_space,
                gutter,
                note_height,
            );
        }
    }

    if note_needed {
        let bottom = box_height.max(1) as i32 - padding;
        if body.y + note_height <= bottom {
            let remaining = doc.total_lines().saturating_sub(first_line + body.emitted);
            let text = if remaining > 0 {
                if doc.read_truncated {
                    format!("… {remaining} more lines (file truncated)")
                } else {
                    format!("… {remaining} more lines")
                }
            } else {
                "… the rest of the file is not shown".to_string()
            };

            let mut style = plain_style(BODY_LEVEL);
            style.foreground = blend(rgb(theme.foreground()), rgb(theme.background()), 0.45);
            let run = laid_run(text, style, padding + gutter, metrics);
            let width = run.width;

            body.lines.push(LaidLine {
                runs: vec![run],
                top: body.y,
                height: note_height,
                left: padding + gutter,
                block: LineBlock::Plain,
                // `source` points at the first hidden document line (`first_line + body.emitted`) so
                // a press on the note resolves to the line beneath it; `own_line: false` keeps it
                // from drawing a line number (see `own_line`).
                source: (first_line + body.emitted, 0),
                own_line: false,
            });
            body.y += note_height;
            body.content_right = body.content_right.max(padding + gutter + width);
        }
    }

    LaidOut {
        lines: body.lines,
        width: (body.content_right + padding).clamp(1, box_width.max(1) as i32) as u32,
        height: (body.y + padding).clamp(1, box_height.max(1) as i32) as u32,
        first_line,
        visible_lines: body.emitted,
        gutter,
    }
}

/// Bottom y of the text area in a box of `box_height`: `max(box_height.max(1) - padding,
/// padding + 1) - reserve`, where `reserve` is room kept for the overflow note (`note_height`).
fn body_bottom(box_height: u32, padding: i32, reserve: i32) -> i32 {
    (box_height.max(1) as i32 - padding).max(padding + 1) - reserve
}

/// Earliest document line whose contiguous block above `first_line` still fits in `room` px; returns
/// `first_line` when `first_line == 0`, `room <= 0`, the styled window fails, or the line just above
/// does not fit.
///
/// Walks lines `first_line - 1` downward: each is measured as `visual_lines_of(line, metrics, left,
/// right, room / height + 1)` (the `+ 1` guarantees a line needing more rows than `room` holds
/// yields `needed > room`), and `room -= rows * height` while it fits.
/// CONTRACT: bounded to `take = ceil(room / min_line_height)` lines requested from `styled_window`,
/// since every `line_height` is >= `min_line_height`.
#[allow(clippy::too_many_arguments)] // WHY: document/theme/metrics plus five box values (start line, width, scrollbar, gutter, room).
fn pulled_back_first_line(
    document: &CachedDocument,
    theme: &LoadedTheme,
    metrics: &TextMetrics,
    first_line: usize,
    box_width: u32,
    scrollbar_space: i32,
    gutter: i32,
    room: i32,
) -> usize {
    if first_line == 0 || room <= 0 {
        return first_line;
    }

    let padding = metrics.padding;
    let min_line_height = metrics
        .line_height
        .iter()
        .copied()
        .min()
        .unwrap_or(1)
        .max(1);
    let take = ((room + min_line_height - 1) / min_line_height) as usize;
    let from = first_line.saturating_sub(take);
    let Some(window) = styled_window(&document.key, document, theme, from, first_line - from)
    else {
        return first_line;
    };

    let left = padding + gutter;
    let right = (box_width.max(1) as i32 - padding - scrollbar_space).max(left + 1);
    let mut start = first_line;
    let mut room = room;

    for index in (from..first_line).rev() {
        let Some(line) = window.line(index) else {
            break;
        };

        let height = line_height(line, metrics);
        // `floor(room / height) + 1` rows: a line that fits needs at most `floor(room / height)`
        // rows, and one that does not wraps to the cap so `rows * height > room` either way.
        let max_lines = (room / height) as usize + 1;
        let needed = visual_lines_of(line, metrics, left, right, max_lines).len() as i32 * height;
        if needed > room {
            break;
        }

        room -= needed;
        start = index;
    }

    start
}

/// Lay document lines from `first_line` into the box until the bottom edge; returns `BodyLayout`.
///
/// INVARIANT: styles only a box-sized window — `styled_window(key, document, theme, first_line,
/// wanted)` with `wanted = floor((bottom - padding) / min_line_height) + 2` — so a long file only
/// pays for the visible screenful (syntax highlighting may re-parse from a previous checkpoint; see
/// `src/text/text_preview/document.rs::window_highlighted`).
#[allow(clippy::too_many_arguments)] // WHY: document/theme/metrics plus five box values (start line, box size, scrollbar, gutter, reserve).
fn lay_out_body(
    document: &CachedDocument,
    theme: &LoadedTheme,
    metrics: &TextMetrics,
    first_line: usize,
    box_size: (u32, u32),
    scrollbar_space: i32,
    gutter: i32,
    reserve: i32,
) -> BodyLayout {
    let doc = &document.doc;
    let (box_width, box_height) = box_size;
    let padding = metrics.padding;
    let box_width = box_width.max(1) as i32;
    let left = padding + gutter;
    let right = (box_width - padding - scrollbar_space).max(left + 1);
    let bottom = body_bottom(box_height, padding, reserve);
    let body_advance = metrics.advance[BODY_LEVEL as usize].max(1);
    let min_line_height = metrics
        .line_height
        .iter()
        .copied()
        .min()
        .unwrap_or(1)
        .max(1);

    // `wanted = floor((bottom - padding) / min_line_height) + 2`: max lines that can fit plus 2,
    // so the loop hits a line that overflows (`full = true`) before the window runs out.
    let wanted = (((bottom - padding).max(0) / min_line_height) as usize).saturating_add(2);
    let window = styled_window(&document.key, document, theme, first_line, wanted);

    let mut lines: Vec<LaidLine> = Vec::new();
    let mut y = padding;
    let mut content_right = left + body_advance * MIN_CONTENT_CHARS;
    let mut emitted = 0usize;
    let mut full = false;

    if let Some(window) = window {
        let mut index = first_line;
        while index < doc.scrollable_lines() {
            let Some(line) = window.line(index) else {
                break;
            };

            let height = line_height(line, metrics);
            if y + height > bottom {
                full = true;
                break;
            }

            // Wrap only the rows that fit below `y` (`(bottom - y) / height`): rows past this
            // frame's room are not drawn here.
            let max_lines = ((bottom - y) / height) as usize;
            let visual_lines = visual_lines_of(line, metrics, left, right, max_lines);

            let mut placed = false;
            for (source_char, runs) in visual_lines {
                if y + height > bottom {
                    break;
                }

                // Empty visual line: `unwrap_or(left)` leaves `content_right` unchanged (it starts at
                // `left + body_advance * MIN_CONTENT_CHARS`).
                let right_edge = runs
                    .iter()
                    .map(|run| run.x + run.width)
                    .max()
                    .unwrap_or(left);
                content_right = content_right.max(right_edge);
                lines.push(LaidLine {
                    runs,
                    top: y,
                    height,
                    left: text_left(line, metrics, left),
                    block: line.block,
                    source: (index, source_char),
                    own_line: true,
                });
                y += height;
                placed = true;
            }

            if !placed {
                full = true;
                break;
            }
            emitted += 1;
            index += 1;

            // Window exhausted: layout stops here (no restyle happens in this loop). `wanted`'s +2
            // margin (every height >= `min_line_height`) means the box fills (`full = true`) or
            // `doc.scrollable_lines()` ends first; this break is defensive.
            if index >= window.first + window.lines.len() {
                break;
            }
        }
    }

    BodyLayout {
        lines,
        y,
        content_right,
        emitted,
        full,
    }
}

/// Wrap one `DocLine` inside the text column, returning `(start_char, runs)` per visual row; each
/// `start_char` is the character offset in the document line where the row begins.
///
/// INVARIANT: no horizontal scrolling — a line wider than the column wraps via `wrap_line`. Row
/// count is capped at `max_lines` (`lay_out_body` passes rows that fit the remaining height,
/// `pulled_back_first_line` passes that + 1 to detect overflow), bounding work on a megabyte
/// minified line: rows beyond a full frame's capacity are unreachable because every frame starts
/// at a document line's first visual row.
/// CONTRACT: `LineBlock::Quote` uses `right - metrics.quote_bar - 4` as its text limit (the 4 px
/// inset is unscaled); other blocks use `right`.
/// Shared by `lay_out_body` (placement) and `pulled_back_first_line` (pull-back) so both measure a
/// line's wrapped rows the same way.
fn visual_lines_of(
    line: &DocLine,
    metrics: &TextMetrics,
    left: i32,
    right: i32,
    max_lines: usize,
) -> Vec<(usize, Vec<LaidRun>)> {
    let text_right = match line.block {
        // GOTCHA: 4 px quote inset is unscaled, unlike `metrics.quote_bar`.
        LineBlock::Quote => right - metrics.quote_bar - 4,
        _ => right,
    };

    wrap_line(
        line,
        text_left(line, metrics, left),
        text_right,
        max_lines,
        metrics,
    )
}

/// Left edge of a document line's text: `left + metrics.indent(line.indent)` (indent is in body
/// advances, see `TextMetrics::indent`).
/// Used for both the line's runs (`wrap_line`) and `LaidLine::left`, so an empty line (no runs)
/// still begins where the same line with text would.
fn text_left(line: &DocLine, metrics: &TextMetrics, left: i32) -> i32 {
    left + metrics.indent(line.indent)
}

/// One token from `for_each_token`: a run of `' '` chars (`space: true`) or a run of any other
/// chars, carrying the style of the span it came from.
struct Token {
    text: String,
    style: TextStyle,
    space: bool,
}

/// Split each span of `line` into tokens (`Token`; consecutive `' '` vs non-space chars, other
/// whitespace stays in the word) and pass them to `visit`, carrying `span.style` so colors survive
/// wraps.
///
/// Stops as soon as `visit` returns `false`, so `wrap_line` copies only as much of a megabyte-long
/// minified line as the frame draws.
fn for_each_token(line: &DocLine, mut visit: impl FnMut(Token) -> bool) {
    for span in &line.spans {
        let mut text = String::new();
        let mut space = false;

        for character in span.text.chars() {
            let is_space = character == ' ';
            if !text.is_empty() && is_space != space {
                let token = Token {
                    text: std::mem::take(&mut text),
                    style: span.style,
                    space,
                };
                if !visit(token) {
                    return;
                }
            }
            space = is_space;
            text.push(character);
        }

        if !text.is_empty() {
            let token = Token {
                text,
                style: span.style,
                space,
            };
            if !visit(token) {
                return;
            }
        }
    }
}

/// Build a `LaidRun` at `x`: measures `text` with `character_advances` (`None` for ASCII, which
/// uses one cell per char) and delegates width to `placed_run`.
fn laid_run(text: String, style: TextStyle, x: i32, metrics: &TextMetrics) -> LaidRun {
    let advances = character_advances(&style, &text, metrics.scale);
    placed_run(text, style, x, advances, metrics)
}

/// Assemble a `LaidRun` from already measured per-char `advances` (avoids a second GDI measure in
/// `wrap_line`): `width` = sum of `advances`, else `chars * metrics.advance[level.min(SIZE_LEVELS - 1)].max(1)`.
fn placed_run(
    text: String,
    style: TextStyle,
    x: i32,
    advances: Option<Arc<[i32]>>,
    metrics: &TextMetrics,
) -> LaidRun {
    let width = advances.as_deref().map_or_else(
        || {
            let advance = metrics.advance[(style.level as usize).min(SIZE_LEVELS - 1)].max(1);
            text.chars().count() as i32 * advance
        },
        |advances| advances.iter().sum(),
    );

    LaidRun {
        text,
        style,
        x,
        width,
        advances,
    }
}

/// Width of characters `[from, to)`: sum of `advances[from..to]`, or `to.saturating_sub(from) * advance`
/// when `advances` is `None` or the range is out of bounds.
fn slice_width(advances: Option<&[i32]>, from: usize, to: usize, advance: i32) -> i32 {
    let counted = |from: usize, to: usize| to.saturating_sub(from) as i32 * advance;

    match advances {
        Some(advances) => advances
            .get(from..to)
            .map_or_else(|| counted(from, to), |slice| slice.iter().sum()),
        None => counted(from, to),
    }
}

/// Wrap one `DocLine` at `limit` into at most `max_lines` visual rows `(start_char, runs)`; always
/// returns at least one row (`(0, vec![])` for an empty line).
///
/// Breaks between tokens; drops a space token only when the current row already has runs and
/// `x + width > limit` (leading whitespace stays drawn as the line's indentation); hard-splits a
/// token wider than the remaining room at character boundaries, always taking at least one char so
/// even a box narrower than one glyph draws it.
/// CONTRACT: `start_char` counts dropped spaces too, so each row maps back to document character
/// offsets (a copy and selections use document offsets, not row widths; see `Selection`).
///
/// Non-ASCII tokens are measured through GDI (`character_advances`), not counted: Consolas lacks
/// CJK glyphs, GDI substitutes a linked fallback at its own widths, and a count would place every
/// following run inside the previous glyph's ink and clip the tail.
fn wrap_line(
    line: &DocLine,
    left: i32,
    limit: i32,
    max_lines: usize,
    metrics: &TextMetrics,
) -> Vec<(usize, Vec<LaidRun>)> {
    let mut lines: Vec<(usize, Vec<LaidRun>)> = Vec::new();
    let mut runs: Vec<LaidRun> = Vec::new();
    let mut x = left;
    // `emitted`: chars of the document line processed so far (including dropped spaces);
    // `line_from`: char offset where the current visual row starts.
    let mut emitted = 0usize;
    let mut line_from = 0usize;

    for_each_token(line, |token| {
        let count = token.text.chars().count();
        let advance = metrics.advance[(token.style.level as usize).min(SIZE_LEVELS - 1)].max(1);
        let token_advances = character_advances(&token.style, &token.text, metrics.scale);
        let advances = token_advances.as_deref();
        let width = slice_width(advances, 0, count, advance);

        if token.space {
            // `emitted += count` first: a dropped space is still a character of the document line.
            // Drop only when the row already has runs and the space does not fit (`x + width >
            // limit`); with `runs` empty it is drawn even past the limit, keeping a line's leading
            // indentation in the runs. INVARIANT: indentation stays in the character stream that
            // selections, carets and `find_all` marks index into — dropping it shifted every mark
            // after the indent (see `find_all`, `Selection`).
            emitted += count;
            if !runs.is_empty() && x + width > limit {
                return true;
            }
            runs.push(placed_run(
                token.text,
                token.style,
                x,
                token_advances,
                metrics,
            ));
            x += width;
            return true;
        }

        if x > left && x + width > limit {
            // Word must start a new row and `lines.len() + 1 == max_lines`: no row budget left, so
            // stop (`visit` false) and keep the row already being built.
            if lines.len() + 1 == max_lines {
                return false;
            }
            lines.push((line_from, std::mem::take(&mut runs)));
            line_from = emitted;
            x = left;
        }

        // Fits in the remaining room (`width <= limit - x`): place whole; only a wider word reaches
        // the split below.
        if width <= limit - x {
            runs.push(placed_run(
                token.text,
                token.style,
                x,
                token_advances,
                metrics,
            ));
            x += width;
            emitted += count;
            return true;
        }

        // Word wider than the remaining room (or wider than a full row): split into chunks at char
        // boundaries sized by measured `advances`, taking as many chars as fit `room` (at least 1),
        // so non-ASCII glyphs cut where they actually reach the edge.
        let characters: Vec<char> = token.text.chars().collect();
        let mut offset = 0usize;
        while offset < characters.len() {
            let room = limit - x;
            let mut take = 0usize;
            let mut taken = 0i32;
            while offset + take < characters.len() {
                let next = slice_width(advances, offset + take, offset + take + 1, advance);
                // Always take the first character regardless of `room`: a box narrower than one
                // glyph still draws that glyph rather than nothing.
                if take > 0 && taken + next > room {
                    break;
                }
                taken += next;
                take += 1;
            }
            let take = take.max(1);

            let text: String = characters[offset..offset + take].iter().collect();
            let chunk = slice_width(advances, offset, offset + take, advance);
            let piece = advances.map(|advances| Arc::from(&advances[offset..offset + take]));

            runs.push(placed_run(text, token.style, x, piece, metrics));
            x += chunk;
            offset += take;
            emitted += take;

            if offset < characters.len() {
                if lines.len() + 1 == max_lines {
                    return false;
                }
                lines.push((line_from, std::mem::take(&mut runs)));
                line_from = emitted;
                x = left;
            }
        }

        true
    });

    if !runs.is_empty() {
        lines.push((line_from, runs));
    }
    if lines.is_empty() {
        // Empty `DocLine` (or nothing emitted): return one empty row so the line still takes space.
        lines.push((0, Vec::new()));
    }

    lines
}

/// Row height of a document line in px: max `metrics.line_height` over its spans (level clamped to
/// `SIZE_LEVELS - 1`), or `BODY_LEVEL` height when it has no spans (empty line).
fn line_height(line: &DocLine, metrics: &TextMetrics) -> i32 {
    line.spans
        .iter()
        .map(|span| metrics.line_height[(span.style.level as usize).min(SIZE_LEVELS - 1)])
        .max()
        .unwrap_or(metrics.line_height[BODY_LEVEL as usize])
}

/// Scrollbar geometry (`src/text/text_preview/frame.rs::ScrollBar` with `track` and `thumb` as
/// `(left, top, right, bottom)` in frame coordinates) for a frame showing `visible_lines` of
/// `total_lines` starting at `first_line`.
///
/// CONTRACT: `None` when `total_lines <= visible_lines` or `visible_lines`, `width`, or `height` is
/// `<= 0`. Track: x `(width - padding - bar_width).max(0)..width - padding` with
/// `bar_width = metrics.scrollbar_width()`, y `padding..(height - padding).max(padding + 1)`.
/// Thumb: full track width; height `round(track_height * visible_lines / total_lines)` clamped to
/// `scaled(SCROLLBAR_MIN_THUMB_PIXELS, scale).min(track_height)..=track_height`; `thumb_top = top +
/// round((track_height - thumb_height) * clamp(first_line / (total_lines - visible_lines), 0, 1))`.
/// XREF: the scrollbar column is mirrored by `src/text/pin_chrome/find_bar.rs::scrollbar_room`.
pub(super) fn scrollbar_geometry(
    width: i32,
    height: i32,
    metrics: &TextMetrics,
    first_line: usize,
    visible_lines: usize,
    total_lines: usize,
) -> Option<ScrollBar> {
    if total_lines <= visible_lines || visible_lines == 0 || width <= 0 || height <= 0 {
        return None;
    }

    let padding = metrics.padding;
    let bar_width = metrics.scrollbar_width();
    let right = width - padding;
    let left = (right - bar_width).max(0);
    let top = padding;
    let bottom = (height - padding).max(top + 1);
    let track_height = bottom - top;

    let thumb_height = ((track_height as f32) * (visible_lines as f32 / total_lines as f32))
        .round()
        .clamp(
            scaled(SCROLLBAR_MIN_THUMB_PIXELS, metrics.scale).min(track_height) as f32,
            track_height as f32,
        ) as i32;

    let max_first = (total_lines - visible_lines) as f32;
    let travelled = if max_first > 0.0 {
        (first_line as f32 / max_first).clamp(0.0, 1.0)
    } else {
        0.0
    };
    let thumb_top = top + ((track_height - thumb_height) as f32 * travelled).round() as i32;

    Some(ScrollBar {
        track: (left, top, right, bottom),
        thumb: (left, thumb_top, right, thumb_top + thumb_height),
    })
}

/// Document line (`first_line`) requested by a scrollbar drag to frame `y`: inverse of
/// `scrollbar_geometry`'s thumb placement, dragging by the thumb's middle and clamping the track
/// ends to the document ends regardless of length.
///
/// CONTRACT: `ratio = clamp((y - track.1 - thumb_height / 2) / max(track_height - thumb_height, 1),
/// 0, 1)`; returns `round(ratio * total_lines.saturating_sub(visible_lines))` (`0` when the
/// document fits).
/// XREF callers: `src/ui/preview_window/pointer.rs::text_scroll_drag_target` and
/// `drag_target_for_y`.
pub fn scroll_line_at_track_y(
    track: (i32, i32, i32, i32),
    thumb: (i32, i32, i32, i32),
    y: i32,
    visible_lines: usize,
    total_lines: usize,
) -> usize {
    let track_height = (track.3 - track.1).max(1);
    let thumb_height = (thumb.3 - thumb.1).max(1);
    let travel = (track_height - thumb_height).max(1);
    let ratio = ((y - track.1 - thumb_height / 2) as f32 / travel as f32).clamp(0.0, 1.0);

    let max_first = total_lines.saturating_sub(visible_lines);
    (ratio * max_first as f32).round() as usize
}

// ------------------------------------------------------------------ painting

/// Marks that can overlay a run piece. `Ord` gives precedence where marks overlap (`max` wins):
/// `Find < Current < Selection`.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum RunMark {
    Find,
    Current,
    Selection,
}

/// Ink for a found run's glyphs on a find band: theme `find_highlight_foreground` (`chosen`) if
/// set; else whichever of the run's own `ink` or `page` has greater
/// `|luminance - luminance(background)|` (`src/text/text_paint.rs::luminance`, Rec. 709 sRGB luma),
/// so glyphs stay legible on a strong band.
fn find_ink(ink: [u8; 3], page: [u8; 3], background: [u8; 3], chosen: Option<[u8; 3]>) -> [u8; 3] {
    if let Some(chosen) = chosen {
        return chosen;
    }
    let ink_from = (luminance(ink) - luminance(background)).abs();
    let page_from = (luminance(page) - luminance(background)).abs();
    if page_from > ink_from {
        page
    } else {
        ink
    }
}

/// Intersect a `Selection` with one painted run, returning `(start, end)` character offsets within
/// the run, or `None` when empty, disjoint, or `run_characters == 0`.
///
/// `source` is the painted row's document place (`LaidLine::source` = `(document_line,
/// start_char)`) and `run_start` is the character count of earlier runs in the same painted row, so
/// this run covers document chars `[source.1 + run_start, source.1 + run_start + run_characters)`.
/// That base is what distinguishes wrapped rows of one document line and keeps a selection on one
/// row from covering the other (see `src/text/text_preview/frame.rs::Selection`).
fn selected_part(
    source: (usize, usize),
    run_start: usize,
    run_characters: usize,
    selection: Selection,
) -> Option<(usize, usize)> {
    let ((start_line, start_char), (end_line, end_char)) = selection.ordered();
    let (line, base) = source;
    if line < start_line || line > end_line || run_characters == 0 {
        return None;
    }

    let run_from = base + run_start;
    let run_to = run_from + run_characters;
    let from = if line == start_line {
        start_char.max(run_from)
    } else {
        run_from
    };
    let to = if line == end_line {
        end_char.min(run_to)
    } else {
        run_to
    };

    (from < to).then(|| (from - run_from, to - run_from))
}

/// Paint a laid-out frame into `surface`: background, block decorations (`Code`/`Quote`), gutter
/// line numbers, text runs, selection/find marks over runs, and the scrollbar when supplied.
///
/// CONTRACT: every non-empty run is drawn with an opaque background rectangle (`ETO_OPAQUE`); the
/// initial page `fill` paints the whole band, so unused row tails and gaps between blocks are
/// already the right colour.
/// SAFETY: caller must not hold a Rust slice over `surface.bits()` during the call (GDI writes the
/// DIB through `surface.dc`); `paint` itself keeps no such slice across any draw.
/// `damage`: `Some((top, bottom))` limits fills to that band and skips rows outside it (see
/// `PaintedFrame` and `the_shift_of`).
#[allow(clippy::too_many_arguments)] // WHY: surface, laid-out page, theme/metrics, and overlays (scrollbar, selection, find, damage band) are one paint call.
pub(super) unsafe fn paint(
    surface: &DibSurface,
    laid_out: &LaidOut,
    theme: &LoadedTheme,
    metrics: &TextMetrics,
    scrollbar: Option<&ScrollBar>,
    selection: Option<Selection>,
    find: Option<&FindHighlights>,
    damage: Option<(i32, i32)>,
) {
    let width = surface.width as i32;
    let page = rgb(theme.background());
    let band_color = blend(page, rgb(theme.foreground()), 0.08);
    // Selection: theme `settings.selection`, else `blend(page, foreground, 0.25)`; selection ink is
    // theme `settings.selection_foreground` when set, else the run's own ink.
    let highlight = theme
        .theme()
        .settings
        .selection
        .map(rgb)
        .unwrap_or_else(|| blend(page, rgb(theme.foreground()), 0.25));
    let highlight_foreground = theme.theme().settings.selection_foreground.map(rgb);
    let selection = selection.filter(|selection| !selection.is_empty());

    // Find colours: `find_color` = theme `settings.find_highlight` or `blend(page, foreground, 0.65)`
    // (derived shade kept stronger than the selection's 0.25 wash); `find_background =
    // blend(page, find_color, 0.75)`. Other matches use `find_background`, the current one uses
    // `find_color` itself; ink via `find_ink` with `find_highlight_foreground` when set.
    // XREF: `FindHighlights` in `src/text/text_preview/frame.rs`.
    let find_color = theme
        .theme()
        .settings
        .find_highlight
        .map(rgb)
        .unwrap_or_else(|| blend(page, rgb(theme.foreground()), 0.65));
    let find_background = blend(page, find_color, 0.75);
    let find_foreground = theme.theme().settings.find_highlight_foreground.map(rgb);

    // Painted band for a shifted frame: rows outside it are already on screen shifted (see
    // `PaintedFrame`). `fill` clamps every rect to the band and `in_the_band` skips lines outside
    // it; `the_shift_of` puts the band edges on row boundaries, so any line passing `in_the_band`
    // lies wholly inside the band.
    let band = damage.map(|(top, bottom)| RECT {
        left: 0,
        top,
        right: width,
        bottom,
    });
    let fill = |rect: RECT, color: [u8; 3]| {
        let rect = match band {
            Some(band) => RECT {
                top: rect.top.max(band.top),
                bottom: rect.bottom.min(band.bottom),
                ..rect
            },
            None => rect,
        };
        fill_rect(surface, rect, color);
    };

    fill(
        RECT {
            left: 0,
            top: 0,
            right: width,
            bottom: surface.height as i32,
        },
        page,
    );

    // Rows outside the band are already on screen, so their runs are never sent to GDI (see
    // `PaintedFrame`).
    // GOTCHA: skip lines rather than clip them — GDI lowers text antialiasing inside a clip region,
    // so clipping makes in-band glyphs lighter than the same glyphs painted unclipped and the seam
    // shimmers. Each run's clip rect is its own row, so a run in the band cannot touch rows outside
    // it.
    let in_the_band = |line: &LaidLine| match band {
        Some(band) => line.top + line.height > band.top && line.top < band.bottom,
        None => true,
    };
    for line in laid_out.lines.iter().filter(|line| in_the_band(line)) {
        match line.block {
            LineBlock::Code => fill(
                RECT {
                    left: 0,
                    top: line.top,
                    right: width,
                    bottom: line.top + line.height,
                },
                band_color,
            ),
            LineBlock::Quote => {
                let bar = theme.style_for_scopes(&["markup.quote"]).foreground;
                fill(
                    RECT {
                        left: 0,
                        top: line.top,
                        right: metrics.quote_bar,
                        bottom: line.top + line.height,
                    },
                    rgb(bar),
                );
            }
            LineBlock::Plain => {}
        }
    }

    let mut painter = RunPainter::new(surface, metrics.scale);

    // Line numbers for document lines, right-aligned in the gutter (`right = padding + gutter -
    // gutter_gap`, `x >= padding`), labelled `source.0 + 1`.
    // Drawn only when `laid_out.gutter > 0` and `line.own_line && line.source.1 == 0`: no number on
    // the overflow note or on wrapped tails (see `gutter_width`, `own_line`, `source`).
    if laid_out.gutter > 0 {
        let advance = metrics.advance[BODY_LEVEL as usize].max(1);
        let right = metrics.padding + laid_out.gutter - gutter_gap(metrics);
        let mut style = plain_style(BODY_LEVEL);
        style.foreground = blend(rgb(theme.foreground()), rgb(theme.background()), 0.45);

        for line in laid_out.lines.iter().filter(|line| in_the_band(line)) {
            if !line.own_line || line.source.1 != 0 {
                continue;
            }

            let number = (line.source.0 + 1).to_string();
            let width = number.chars().count() as i32 * advance;
            let x = (right - width).max(metrics.padding);
            painter.draw(
                &number,
                x,
                RECT {
                    left: x,
                    top: line.top,
                    right: x + width,
                    bottom: line.top + line.height,
                },
                &style,
                style.foreground,
                page,
            );
        }
    }

    for line in laid_out.lines.iter().filter(|line| in_the_band(line)) {
        let mut run_start = 0usize;

        for run in &line.runs {
            let run_characters = run.text.chars().count();

            // Marks over this run as run-relative char offsets `(from, to, RunMark)`: optional
            // selection plus every `FindHighlights::matches` entry intersecting it (`current` ->
            // `Current`, others -> `Find`).
            // `find_all` advances past each match (`from = at + needle.len()`), so matches never
            // overlap; the only possible overlap is a find under the selection, resolved by
            // `RunMark` ordering.
            let mut marks: Vec<(usize, usize, RunMark)> = Vec::new();
            if let Some(part) = selection.and_then(|selection| {
                selected_part(line.source, run_start, run_characters, selection)
            }) {
                marks.push((part.0, part.1, RunMark::Selection));
            }
            if let Some(find) = find {
                for (index, at) in find.matches.iter().enumerate() {
                    if let Some((from, to)) =
                        selected_part(line.source, run_start, run_characters, *at)
                    {
                        let mark = if find.current == Some(index) {
                            RunMark::Current
                        } else {
                            RunMark::Find
                        };
                        marks.push((from, to, mark));
                    }
                }
            }

            run_start += run_characters;

            if run.text.is_empty() {
                continue;
            }

            let run_background = match (run.style.background, line.block) {
                (Some(color), _) => color,
                (None, LineBlock::Code) => band_color,
                (None, _) => page,
            };

            let rect = RECT {
                left: run.x,
                top: line.top,
                right: run.x + run.width,
                bottom: line.top + line.height,
            };

            if marks.is_empty() {
                painter.draw_at(
                    &run.text,
                    rect.left,
                    rect,
                    &run.style,
                    run.style.foreground,
                    run_background,
                    run.advances.as_deref(),
                );
                continue;
            }

            // Cut the run at mark boundaries (`edges`: `0`, every mark `from`/`to`, `run_characters`;
            // sorted and deduped) and draw each piece `[start, end)` with the highest-precedence
            // covering mark: `Selection` -> `(selection ink, highlight)`, `Current` ->
            // `find_ink(..., find_color, ...)` over `find_color`, `Find` -> same over
            // `find_background`, none -> run colours.
            // Piece x/clip = `run.edge(start)..run.edge(end)` and `advances[start..end]`, so GDI
            // draws measured-width (e.g. CJK) glyphs at their columns (see `cell_edge`).
            let characters: Vec<char> = run.text.chars().collect();
            let mut edges = vec![0usize, run_characters];
            for (from, to, _) in &marks {
                edges.push(*from);
                edges.push(*to);
            }
            edges.sort_unstable();
            edges.dedup();

            for pair in edges.windows(2) {
                let (start, end) = (pair[0], pair[1]);
                if start >= end {
                    continue;
                }

                let mark = marks
                    .iter()
                    .filter(|(from, to, _)| *from <= start && *to >= end)
                    .map(|(_, _, mark)| *mark)
                    .max();
                let (foreground, background) = match mark {
                    Some(RunMark::Selection) => (
                        highlight_foreground.unwrap_or(run.style.foreground),
                        highlight,
                    ),
                    Some(RunMark::Current) => (
                        find_ink(run.style.foreground, page, find_color, find_foreground),
                        find_color,
                    ),
                    Some(RunMark::Find) => (
                        find_ink(run.style.foreground, page, find_background, find_foreground),
                        find_background,
                    ),
                    None => (run.style.foreground, run_background),
                };

                let piece: String = characters[start..end].iter().collect();
                let left = run.edge(start);
                let right = run.edge(end);
                let advances = run
                    .advances
                    .as_deref()
                    .and_then(|advances| advances.get(start..end));
                painter.draw_at(
                    &piece,
                    left,
                    RECT {
                        left,
                        right,
                        ..rect
                    },
                    &run.style,
                    foreground,
                    background,
                    advances,
                );
            }
        }
    }

    // ORDER: drop `painter` here — `RunPainter::drop` restores the DC's previous font before its
    // `FontCache` deletes the owned fonts (`HFONT`; GDI cannot delete a selected font).
    drop(painter);

    // ORDER: scrollbar painted last so it sits above all text, including lines reaching the right
    // edge. Filled via `fill_rect` directly, not the band-clamped `fill`: the thumb moves even when
    // the text rows were shifted, so it must paint outside the damage band too (track
    // `blend(page, foreground, 0.10)`, thumb `blend(page, foreground, 0.45)`; see `the_shift_of`).
    if let Some(scrollbar) = scrollbar {
        let (left, top, right, bottom) = scrollbar.track;
        fill_rect(
            surface,
            RECT {
                left,
                top,
                right,
                bottom,
            },
            blend(page, rgb(theme.foreground()), 0.10),
        );

        let (left, top, right, bottom) = scrollbar.thumb;
        fill_rect(
            surface,
            RECT {
                left,
                top,
                right,
                bottom,
            },
            blend(page, rgb(theme.foreground()), 0.45),
        );
    }
}
