//! Pinned-page find-bar card: layout in window coordinates, hit-testing, and pixel painting.
//!
//! The card floats over the page's top-right corner below the caption, in window coordinates
//! because that is where presses arrive (`src/ui/preview_window/text_find.rs::find_bar`, `::press`).
//! It is drawn into the pin's own surface rather than carried in a chrome strip: a pinned page's
//! whole band is this app's own pixels, so there is no hosted window standing over it — the road
//! the volume popup takes over a picture, minus the layered strip that popup adds over a hosted
//! film (`src/ui/preview_window/pin_chrome_strips.rs`).
//!
//! Layout is ONE row: query field, `case` (`Aa`), `whole_word` (`W`), `count` (`count_text`,
//! `current/total`), `previous`/`next` chevrons, `close` cross. Every metric is multiplied by the
//! display scale factor (`DpiScale::from_dpi(dpi).factor()`, integer metrics via
//! `text_paint::scaled`). Nothing is a Windows edit control: the query is GDI text in app pixels,
//! and the field keeps `caret`/`anchor` as UTF-8 byte indices on char boundaries
//! (`src/ui/preview_window/text_find_field.rs::Field`), which this card maps to character columns
//! (`char_index`, `query_columns`).
//!
//! INVARIANT: a query wider than `bar.query` scrolls under its caret; `query_run` derives the
//! scroll origin from the caret on every paint/press (never stored), and `in_the_field` in
//! `paint_find_bar` clips the run, its selection wash and its boxes to `bar.query`.
//!
//! INVARIANT: the caret blink is clocked by `src/ui/preview_window/text_find_field.rs::CaretBlink`;
//! `paint_find_bar` only reads `FindBarPaint::caret_lit`. `src/ui/preview_window/text_find.rs::settle`
//! advances it on pin ticks (`the_caret_turned`), and every edit/press calls `CaretBlink::restart`
//! (solid) so typing never lands in the dark half.
//!
//! Controls are buttons: a hovered box is washed `FIND_BAR_HOVER_WASH`, a held box
//! `FIND_BAR_PRESSED_WASH` with its mark inked `palette.accent`; a switched-on `Aa`/`W` carries the
//! `palette.accent` wash `FIND_BAR_ON_WASH` under both. Only `Previous`/`Next` repeat while held
//! (`src/ui/preview_window/text_find.rs::take_the_press`, `::step_the_hold`).

use super::bubble::{TOOLTIP_GAP_PIXELS, TOOLTIP_PADDING_PIXELS, TOOLTIP_RADIUS};
use super::primitives::{
    caption_style, draw_cross, fill_box, fill_round_rect, measure_run, measure_text,
    stroke_round_rect, stroke_segment, surface_pixels, ChromePalette,
};
use crate::text::text_paint::{self, DibSurface};
use windows::Win32::Foundation::RECT;

/// Card metrics in logical pixels, multiplied by the display scale factor: width, row height,
/// padding, top/right page margin, scrollbar clearance gap, corner radius, shadow offset.
///
/// WHY width 380: everything sits on ONE row (query field, two switches, count, three commands),
/// so the card takes an editor find-widget width. `find_bar_layout` narrows the card on a smaller
/// page (`min(scaled(FIND_BAR_WIDTH), max(right - margin, padding * 2 + side), right)`) instead
/// of dropping the field; the card keeps `panel.left >= 0` and gives up its left margin first.
const FIND_BAR_WIDTH: i32 = 380;
const FIND_BAR_ROW_HEIGHT: i32 = 22;
const FIND_BAR_PADDING: f32 = 7.0;
pub(super) const FIND_BAR_MARGIN: f32 = 10.0;
/// Extra gap between the card's right edge and the page's scrollbar column, on top of
/// `FIND_BAR_MARGIN`: `scrollbar_room` subtracts page padding + bar width + this gap from `width`,
/// leaving the card `FIND_BAR_MARGIN + FIND_BAR_SCROLLBAR_GAP` clear of the scrollbar's left edge
/// (`src/text/text_preview/layout.rs::scrollbar_geometry`).
pub(super) const FIND_BAR_SCROLLBAR_GAP: f32 = 10.0;
const FIND_BAR_RADIUS: f32 = 9.0;
const FIND_BAR_SHADOW: f32 = 2.0;
/// Minimum count-column width in logical pixels; the actual column is
/// `max(scaled(FIND_BAR_COUNT_WIDTH), measured width of the count text)` (`query_columns`), so a
/// wider count (`1210/19000`) takes room from the field instead of being clipped (`count_text`).
pub(super) const FIND_BAR_COUNT_WIDTH: i32 = 44;
/// Gap between controls of the same group (close/next/previous, `whole_word`/`case`).
const FIND_BAR_GAP: i32 = 2;
/// Wider gap separating groups: previous|count, count|`whole_word`, `case`|query (floored at
/// `FIND_BAR_GAP` in `find_bar_layout`).
const FIND_BAR_GROUP_GAP: i32 = 9;

/// Step-chevron and close-cross metrics in logical pixels.
///
/// `step_mark_shape` uses width `scaled(FIND_BAR_CHEVRON_WIDTH).max(6)` and height
/// `scaled(FIND_BAR_CHEVRON_HEIGHT).max(2)` rounded up to even (9 x 6 at 100%) so the apex lands
/// on a pixel centre (`step_mark_legs`). `FIND_BAR_MARK_STROKE` is the capsule thickness passed
/// straight to `src/text/pin_chrome/primitives.rs::stroke_segment` for step marks;
/// `src/text/pin_chrome/primitives.rs::draw_cross` receives the same thickness for the close cross
/// but narrows it by `FRAC_1_SQRT_2` internally (as `src/text/pin_chrome/primitives.rs::draw_chevron`
/// does), with span `scaled(FIND_BAR_CLOSE_SPAN).max(4)`.
const FIND_BAR_CHEVRON_WIDTH: i32 = 9;
const FIND_BAR_CHEVRON_HEIGHT: i32 = 5;
const FIND_BAR_CLOSE_SPAN: i32 = 8;
const FIND_BAR_MARK_STROKE: f32 = 1.6;

/// Control-box wash fractions, blended from the card face `panel_color = palette.hover(0.05)`
/// toward `toward` (white in dark themes, black in light;
/// `src/text/pin_chrome/primitives.rs::ChromePalette::hover` blends toward the same colour).
///
/// `FIND_BAR_HOVER_WASH` (0.10) and `FIND_BAR_PRESSED_WASH` (0.18) match the regular caption
/// button washes in `src/text/pin_chrome/caption.rs::paint_button` (`palette.hover(0.10)` /
/// `palette.hover(0.18)`; its close button uses fixed reds and its state buttons use
/// 0.10/0.15/0.18). `FIND_BAR_ON_WASH` (0.24) is a switched-on switch's `palette.accent` wash,
/// which lies under any hover/press wash.
const FIND_BAR_HOVER_WASH: f32 = 0.10;
const FIND_BAR_PRESSED_WASH: f32 = 0.18;
const FIND_BAR_ON_WASH: f32 = 0.24;

/// Selection wash fraction: `blend(panel_color, palette.foreground, 0.25)`, matching the page's
/// fallback selection highlight `blend(page, theme.foreground, 0.25)` when the theme names no
/// selection colour (`src/text/text_preview/layout.rs::paint`).
const FIND_BAR_SELECTION_WASH: f32 = 0.25;

/// Caret clearance from the field edge, in logical pixels, when a too-wide query scrolls to keep
/// the caret in view: `query_run` uses
/// `DpiScale::from_dpi(dpi).scaled(FIND_BAR_CARET_MARGIN).max(1)` and keeps the caret at least
/// that far inside `bar.query`.
pub(super) const FIND_BAR_CARET_MARGIN: i32 = 2;

/// Find-bar geometry in window coordinates: `panel`, plus one row of boxes across it — query
/// field, `case` (`Aa`), `whole_word` (`W`), `count`, `previous`/`next`, `close`.
///
/// CONTRACT: all-zero rects (`FindBar::default()`) mean no card: `paint_find_bar` returns early and
/// `holds`/`part_at`/`holds_query` answer `false` (`inside` on an empty rect).
#[derive(Clone, Copy, Default)]
pub(crate) struct FindBar {
    pub(crate) panel: RECT,
    /// Query field: a press inside places the caret
    /// (`src/ui/preview_window/text_find.rs::press_the_field`).
    pub(crate) query: RECT,
    pub(crate) count: RECT,
    /// Case-sensitive switch, labelled `Aa`.
    pub(crate) case: RECT,
    /// Whole-word switch, labelled `W`.
    pub(crate) whole_word: RECT,
    pub(crate) previous: RECT,
    pub(crate) next: RECT,
    pub(crate) close: RECT,
}

/// The card's five controls, matched by name rather than index so adding or moving a box cannot
/// silently re-map a press, a hover or a held repeat.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum FindBarPart {
    Case,
    WholeWord,
    Previous,
    Next,
    Close,
}

impl FindBar {
    /// Control at window point `(x, y)`, if any: checks `case`, `whole_word`, `previous`,
    /// `next`, `close` in that order, so on a narrow page where clamped boxes overlap the first
    /// match in left-to-right order wins (switches before commands).
    pub(crate) fn part_at(&self, x: i32, y: i32) -> Option<FindBarPart> {
        [
            (self.case, FindBarPart::Case),
            (self.whole_word, FindBarPart::WholeWord),
            (self.previous, FindBarPart::Previous),
            (self.next, FindBarPart::Next),
            (self.close, FindBarPart::Close),
        ]
        .into_iter()
        .find(|(rect, _)| inside(*rect, x, y))
        .map(|(_, part)| part)
    }

    /// Whether `(x, y)` is anywhere on `panel` — face, controls or padding. A press on the card
    /// never reaches the page beneath (`src/ui/preview_window/text_find.rs::press`).
    pub(crate) fn holds(&self, x: i32, y: i32) -> bool {
        inside(self.panel, x, y)
    }

    /// Whether `(x, y)` is inside `query`: a press there places the caret instead of asking nothing
    /// of the bar (`src/ui/preview_window/text_find.rs::press_the_field`).
    pub(crate) fn holds_query(&self, x: i32, y: i32) -> bool {
        inside(self.query, x, y)
    }
}

/// Snapshot of what the card says, owned by value so the paint never holds `CURRENT_MEDIA`.
///
/// CONTRACT: built in `src/ui/preview_window/text_find.rs::find_bar_over` from `FindState`; the
/// same value-not-borrow rule `src/ui/preview_window/paint.rs::PinnedPaint` follows.
pub(crate) struct FindBarPaint {
    pub(crate) query: String,
    /// Caret and selection anchor as UTF-8 byte indices into `query` on char boundaries.
    /// `anchor == caret` means no selection; otherwise the range between `min..max` is washed and
    /// the caret is drawn at `caret`, whichever end that is
    /// (`src/ui/preview_window/text_find_field.rs::Field`).
    pub(crate) caret: usize,
    pub(crate) anchor: usize,
    /// Whether the caret is drawn on this paint (`CaretBlink::lit()`): solid after every edit or
    /// press (`CaretBlink::restart`), toggled once per
    /// `src/ui/preview_window/text_find.rs::caret_blink` interval by the pin tick
    /// (`src/ui/preview_window/text_find.rs::settle` -> `the_caret_turned`).
    pub(crate) caret_lit: bool,
    /// `hovered`: control under the pointer (`src/ui/preview_window/text_find.rs::hover`);
    /// `pressed`: control held by a press until release (`::press` -> `take_the_press`, `::release`),
    /// which also arms the `Previous`/`Next` repeat (`::step_the_hold`).
    pub(crate) hovered: Option<FindBarPart>,
    pub(crate) pressed: Option<FindBarPart>,
    /// 0-based index of the current match in the matches list, or `None` when there are none
    /// (`src/ui/preview_window/text_find.rs::current_at_or_after` and `::stepped` return `None`
    /// iff total == 0).
    /// `count_text` adds 1 for display and prints `0/0` when `total == 0`.
    pub(crate) current: Option<usize>,
    pub(crate) total: usize,
    pub(crate) case_sensitive: bool,
    pub(crate) whole_word: bool,
}

/// Count label: 1-based `current + 1` out of `total`, or `0/0` when `total == 0`.
///
/// CONTRACT: `current == None` with `total > 0` renders `0/{total}` (no match selected);
/// `find_bar_layout` takes this text to size the count column so the field is laid out against
/// the count really drawn (`src/ui/preview_window/text_find.rs::find_bar_over` calls this via
/// the re-export `src/text/pin_chrome.rs::find_bar_count_text`).
pub(crate) fn count_text(current: Option<usize>, total: usize) -> String {
    if total == 0 {
        "0/0".to_string()
    } else {
        format!("{}/{}", current.map_or(0, |current| current + 1), total)
    }
}

/// Layout of the find card for a page band `width` x `height` starting at window row `top`.
///
/// All returned rects are in window coordinates (the page band starts below the pin caption, so
/// every row includes `top`). The card is anchored to the page's top-right corner with
/// `FIND_BAR_MARGIN` from its top and right edges.
///
/// CONTRACT:
/// - `count` is the text `count_text` will draw; the count column width is
///   `max(scaled(FIND_BAR_COUNT_WIDTH), last element of query_columns(count, dpi))`, so a wider
///   count takes room from the query field rather than being clipped.
/// - `scrollbar = true` subtracts `scrollbar_room` from the right edge: the page scrollbar column is
///   `[width - scaled(PADDING_PIXELS) - scaled(SCROLLBAR_WIDTH_PIXELS).max(1), width - scaled(PADDING_PIXELS)]`
///   (`src/text/text_preview/layout.rs::scrollbar_geometry`,
///   `src/text/text_paint.rs::TextMetrics::scrollbar_width`), so `panel.right` lands
///   `FIND_BAR_MARGIN + FIND_BAR_SCROLLBAR_GAP` left of the scrollbar instead of over it. The page's
///   own text column keeps the same kind of clearance via
///   `src/text/text_paint.rs::TextMetrics::scrollbar_space`.
/// - Card width = `min(scaled(FIND_BAR_WIDTH), max(right - margin, padding * 2 + side), right)`
///   where `right = (width - margin - scrollbar_room).max(1)`; card height = `padding * 2 + row`.
///   `panel_width <= right`, so `panel.left >= 0`; on a narrow page the left margin is given up
///   before the card shrinks further.
/// - If `height - margin < padding * 2 + row`, returns `FindBar::default()` (zeroed rects, no card
///   painted) so the card cannot be drawn over the transport bar below the page band.
///
/// Row order (left to right): query field, `case`, `whole_word`, count, `previous`, `next`,
/// `close`. Control boxes are clamped so `left >= panel.left + padding` (`on_the_card`); on a panel
/// narrower than `padding * 2 + side` boxes come out narrower than `side`, and a box whose `right`
/// is already left of `panel.left + padding` gets `left >= right` (empty rect; `inside` never
/// matches it).
pub(crate) fn find_bar_layout(
    width: i32,
    height: i32,
    top: i32,
    dpi: u32,
    count: &str,
    scrollbar: bool,
) -> FindBar {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let margin = text_paint::scaled(FIND_BAR_MARGIN as i32, scale);
    let padding = text_paint::scaled(FIND_BAR_PADDING as i32, scale);
    let row = text_paint::scaled(FIND_BAR_ROW_HEIGHT, scale);
    let gap = text_paint::scaled(FIND_BAR_GAP, scale).max(1);
    let group_gap = text_paint::scaled(FIND_BAR_GROUP_GAP, scale).max(gap);
    // Count column: scaled floor, widened to the measured count so the right-aligned count in
    // paint_find_bar fits between `previous` and `whole_word`.
    let count_width = text_paint::scaled(FIND_BAR_COUNT_WIDTH, scale)
        .max(query_columns(count, dpi).last().copied().unwrap_or(0));
    // Command boxes are squares: `side = row` (22 logical px at 100%).
    let side = row;

    // Right edge = width - margin - scrollbar room. Width is capped at FIND_BAR_WIDTH and shrunk to
    // the room left of the right margin, floored at padding * 2 + side while that fits, then capped
    // at `right` so panel.left never goes below 0.
    let right = (width - margin - scrollbar_room(scrollbar, scale)).max(1);
    let panel_width = text_paint::scaled(FIND_BAR_WIDTH, scale)
        .min((right - margin).max(padding * 2 + side))
        .min(right);
    let wanted_height = padding * 2 + row;
    let panel_top = top + margin;
    // Too short for the row plus top/bottom margin: no card at all (zeroed FindBar) rather than
    // one painted over the transport bar below the page band.
    if height - margin < wanted_height {
        return FindBar::default();
    }
    let panel_height = wanted_height;

    let panel = RECT {
        left: right - panel_width,
        top: panel_top,
        right,
        bottom: panel_top + panel_height,
    };

    // Row laid out right to left: close, next, previous (`FIND_BAR_GAP` apart), count
    // (`FIND_BAR_GROUP_GAP` from previous), whole_word (`FIND_BAR_GROUP_GAP` from count), case
    // (`FIND_BAR_GAP` from whole_word); query takes the rest up to `FIND_BAR_GROUP_GAP` left of
    // case.
    let inner_right = panel.right - padding;
    let row_top = panel.top + padding;
    let close = RECT {
        left: inner_right - side,
        top: row_top,
        right: inner_right,
        bottom: row_top + row,
    };
    let next = RECT {
        left: close.left - gap - side,
        top: row_top,
        right: close.left - gap,
        bottom: row_top + row,
    };
    let previous = RECT {
        left: next.left - gap - side,
        top: row_top,
        right: next.left - gap,
        bottom: row_top + row,
    };
    let count = RECT {
        left: previous.left - group_gap - count_width,
        top: row_top,
        right: previous.left - group_gap,
        bottom: row_top + row,
    };
    let whole_word = RECT {
        left: count.left - group_gap - side,
        top: row_top,
        right: count.left - group_gap,
        bottom: row_top + row,
    };
    let case = RECT {
        left: whole_word.left - gap - side,
        top: row_top,
        right: whole_word.left - gap,
        bottom: row_top + row,
    };
    let query_row = RECT {
        left: panel.left + padding,
        top: row_top,
        right: (case.left - group_gap).max(panel.left + padding + 1),
        bottom: row_top + row,
    };

    // Keep every control's left edge on the card: a box pushed off the left side would answer
    // part_at where nothing is drawn. Right edge unchanged; if left >= right after clamping the
    // rect is empty and `inside` never matches it.
    let on_the_card = |rect: RECT| RECT {
        left: rect.left.max(panel.left + padding),
        ..rect
    };

    FindBar {
        panel,
        query: query_row,
        count,
        case: on_the_card(case),
        whole_word: on_the_card(whole_word),
        previous: on_the_card(previous),
        next: on_the_card(next),
        close: on_the_card(close),
    }
}

/// Vertical space kept below the card for a switch tooltip, in scaled pixels: `gap + padding +
/// tooltip_cell + shadow` from `tooltip_shape`. `find_bar_surface_size` adds it to the card
/// height so the tooltip name can be drawn on the same surface and carried across below the card
/// (`paint_find_bar`; `src/text/pin_chrome/bubble.rs::paint_tooltip`).
fn tooltip_room(dpi: u32) -> i32 {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let (padding, gap, _, shadow) = tooltip_shape(scale);
    gap + padding + tooltip_cell(scale) + shadow
}

/// Tooltip text cell height at `scale`: `scaled(LEVEL_FONT_PIXELS[BODY_LEVEL])`.
fn tooltip_cell(scale: f32) -> i32 {
    text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    )
}

/// Right-edge room taken by the page scrollbar in device pixels: `0` when `scrollbar == false`;
/// otherwise `scaled(PADDING_PIXELS) + scaled(SCROLLBAR_WIDTH_PIXELS).max(1) +
/// scaled(FIND_BAR_SCROLLBAR_GAP)`.
///
/// Matches `src/text/text_preview/layout.rs::scrollbar_geometry`: the scrollbar column is
/// `[width - padding - bar_width, width - padding]` with `padding = scaled(PADDING_PIXELS)` and
/// `bar_width = scaled(SCROLLBAR_WIDTH_PIXELS).max(1)`
/// (`src/text/text_paint.rs::TextMetrics::scrollbar_width`). Subtracting this from `width -
/// FIND_BAR_MARGIN` puts `panel.right` at `scrollbar_left - FIND_BAR_MARGIN -
/// FIND_BAR_SCROLLBAR_GAP`.
fn scrollbar_room(scrollbar: bool, scale: f32) -> i32 {
    if !scrollbar {
        return 0;
    }
    text_paint::scaled(text_paint::PADDING_PIXELS as i32, scale)
        + text_paint::scaled(text_paint::SCROLLBAR_WIDTH_PIXELS, scale).max(1)
        + text_paint::scaled(FIND_BAR_SCROLLBAR_GAP as i32, scale)
}

/// `(padding, gap, radius, shadow)` of a switch tooltip at `scale`, in scaled pixels: padding
/// `scaled(TOOLTIP_PADDING_PIXELS)`, gap `scaled(TOOLTIP_GAP_PIXELS)` (same as
/// `src/text/pin_chrome/bubble.rs::tooltip_gap`), radius `(TOOLTIP_RADIUS * scale).max(1.0)`,
/// shadow `(2.0 * scale).round().max(1) as i32` — the same four formulas
/// `src/text/pin_chrome/bubble.rs::{tooltip_panel_size, paint_tooltip, tooltip_shadow}` use.
/// GOTCHA: keep in sync with `src/text/pin_chrome/bubble.rs::tooltip_shadow` (see its doc).
fn tooltip_shape(scale: f32) -> (i32, i32, f32, i32) {
    (
        text_paint::scaled(TOOLTIP_PADDING_PIXELS as i32, scale),
        text_paint::scaled(TOOLTIP_GAP_PIXELS as i32, scale),
        (TOOLTIP_RADIUS * scale).max(1.0),
        (2.0 * scale).round().max(1.0) as i32,
    )
}

/// Tooltip text for a switch, or `None` for the three command buttons: only `Case` (`Aa`) and
/// `WholeWord` (`W`) have names rather than standard icon marks.
///
/// Lang keys `pin.find.match_case` (`Match Case`) and `pin.find.match_whole_word`
/// (`Match Whole Word`) in `lang/en-US.json`.
///
/// `paint_find_bar` asks this only for `state.hovered`; a press does not clear `hovered`, so a held
/// switch keeps its tooltip while the pointer stays over it.
fn switch_tooltip(part: FindBarPart) -> Option<String> {
    match part {
        FindBarPart::Case => Some(crate::lang::tr!("pin.find.match_case")),
        FindBarPart::WholeWord => Some(crate::lang::tr!("pin.find.match_whole_word")),
        _ => None,
    }
}

/// Size of the DIB surface `paint_find_bar` draws text on: `(max(1, panel width), max(1, panel
/// height) + tooltip_room(dpi).max(0))`.
///
/// CONTRACT: the caller creates a `DibSurface` of this size and blanks it to zero before each
/// paint; `carry_text_across` treats non-zero alpha as text to carry onto the window's pixels, and
/// the bottom `tooltip_room` rows hold a hovered switch's tooltip name.
/// XREF: `src/ui/preview_window/paint.rs::paint_pin_find_bar`.
pub(crate) fn find_bar_surface_size(card: &FindBar, dpi: u32) -> (u32, u32) {
    (
        (card.panel.right - card.panel.left).max(1) as u32,
        (card.panel.bottom - card.panel.top).max(1) as u32 + tooltip_room(dpi).max(0) as u32,
    )
}

/// Half-open containment: `left <= x < right && top <= y < bottom`. Adjacent boxes that share an
/// edge match one part, never both.
fn inside(rect: RECT, x: i32, y: i32) -> bool {
    x >= rect.left && x < rect.right && y >= rect.top && y < rect.bottom
}

/// Left column at which a run of width `measured` is drawn: `min(query.left, query.right -
/// measured)`. Left-aligned when it fits; right-aligned (run's end on the field's right edge) when
/// it does not, so the beginning is what is cut. `query_run` scrolls from this resting origin.
pub(super) fn query_origin(bar: &FindBar, measured: i32) -> i32 {
    (bar.query.right - measured).min(bar.query.left)
}

/// Where a query run is drawn in its field, in window coordinates: one value shared by
/// `paint_find_bar` and `query_index_at`, so hit-testing matches the columns that were painted
/// after scrolling.
pub(super) struct QueryRun {
    /// Prefix widths from `measure_run`: `columns[0] == 0`, `columns[k]` is the width of the first
    /// `k` characters (boundary before character `k`), last entry is the full run width.
    pub(super) columns: Vec<i32>,
    /// Window x where character 0 starts (`query_run`).
    pub(super) origin: i32,
}

/// Run layout for `columns` (prefix widths of the whole query) in `bar.query` with the caret at
/// character index `caret`.
///
/// INVARIANT: the scroll origin is derived from `caret`, never stored: a resize, paste or undo
/// cannot leave the field looking at a stale column.
///
/// - A run that fits (`measured <= query.right - query.left`) never scrolls:
///   `origin = query_origin(bar, measured)` (left-aligned), no caret margin is applied.
/// - Otherwise `rest = query_origin(bar, measured)` (right-aligned) and `settled = rest +
///   columns[caret]` (columns past the end fall back to `measured`). If `settled` is inside
///   `[query.left + margin, query.right - margin]` (strict `<`/`>` move it), `origin` stays `rest` —
///   a caret moving inside the visible stretch does not shuffle the text. Outside, `origin` shifts
///   minimally so the caret lands exactly `margin` inside the violated edge; `margin =
///   src/text/pin_chrome/primitives.rs::DpiScale::from_dpi(dpi).scaled(FIND_BAR_CARET_MARGIN).max(1)`.
pub(super) fn query_run(bar: &FindBar, columns: Vec<i32>, caret: usize, dpi: u32) -> QueryRun {
    let measured = columns.last().copied().unwrap_or(0);
    let rest = query_origin(bar, measured);
    if measured <= bar.query.right - bar.query.left {
        return QueryRun {
            columns,
            origin: rest,
        };
    }

    let caret_column = columns.get(caret).copied().unwrap_or(measured);
    let margin = super::primitives::DpiScale::from_dpi(dpi)
        .scaled(FIND_BAR_CARET_MARGIN)
        .max(1);
    let settled = rest + caret_column;
    let origin = if settled < bar.query.left + margin {
        bar.query.left + margin - caret_column
    } else if settled > bar.query.right - margin {
        bar.query.right - margin - caret_column
    } else {
        rest
    };

    QueryRun { columns, origin }
}

/// Byte index in `query` of the character boundary nearest window x `x`, using the run that a field
/// with its caret at byte `caret` draws (`query_run`).
///
/// CONTRACT: returns `0` for an empty query; past the run's end returns `query.len()`; always a
/// UTF-8 char boundary (byte start of the named character), matching
/// `src/ui/preview_window/text_find_field.rs::Field`'s caret. The press is answered against the run
/// the caret left on the field, not a right-aligned guess.
pub(crate) fn query_index_at(bar: &FindBar, query: &str, caret: usize, x: i32, dpi: u32) -> usize {
    if query.is_empty() {
        return 0;
    }

    let columns = query_columns(query, dpi);
    let run = query_run(bar, columns, char_index(query, caret), dpi);
    let character = index_at_column(&run.columns, run.origin, x);

    query
        .char_indices()
        .nth(character)
        .map_or(query.len(), |(at, _)| at)
}

/// Prefix widths of `query`'s characters, measured with the `caption_style` font (black ink; GDI
/// extents depend only on face and size) on the thread-local 1x1 GDI scratch surface via
/// `src/text/pin_chrome/primitives.rs::GdiTextMeasurer` (`TextMeasurer::measure_run`).
///
/// WHY no palette: a press can arrive while the theme is reloading and a query place is not worth
/// waiting on it. `find_bar_layout` uses this to size the count column; a failed scratch surface
/// falls back to `vec![0]`.
fn query_columns(query: &str, dpi: u32) -> Vec<i32> {
    use super::primitives::{DpiScale, GdiTextMeasurer, TextMeasurer};
    GdiTextMeasurer.measure_run(&caption_style([0, 0, 0]), query, DpiScale::from_dpi(dpi))
}

/// Character boundary nearest window x `x` in a run with prefix widths `columns` starting at
/// `origin` (`QueryRun`).
///
/// `at = x - origin`: `at <= 0` or `columns.len() < 2` -> `0`; otherwise the first boundary with
/// `at < columns[index]` wins, picking `index - 1` when `(at - left) * 2 < right - left` else
/// `index` (ties go right). Past the last column -> `columns.len() - 1`.
pub(super) fn index_at_column(columns: &[i32], origin: i32, x: i32) -> usize {
    let at = x - origin;
    if at <= 0 || columns.len() < 2 {
        return 0;
    }

    for index in 1..columns.len() {
        let (left, right) = (columns[index - 1], columns[index]);
        if at < right {
            let before = (at - left) * 2 < right - left;
            return if before { index - 1 } else { index };
        }
    }

    columns.len() - 1
}

/// Paint the find card into a BGRA premultiplied `buffer` of `width` stride: panel, controls and
/// marks in window pixels, GDI text on `surface` carried across, caret last.
///
/// ORDER:
/// 1. Return early if `bar.panel` is empty (zeroed `FindBar`).
/// 2. Panel shadow, opaque panel, hairline into `buffer`. Flat, not shaded: a gradient behind text
///    shows a band through the glyphs (same as `src/text/pin_chrome/bubble.rs::paint_tooltip`).
/// 3. Control boxes: on-wash (`FIND_BAR_ON_WASH` of accent), then press/hover wash; then marks
///    (`draw_step_mark`, `draw_cross`) in `ink_of` (accent when switched on or pressed).
/// 4. Text on `surface`: selection wash box into `buffer` first, then query pieces, count, switch
///    labels and tooltip name via `src/text/text_paint.rs::RunPainter::draw`, recording each drawn
///    box in `boxes`.
/// 5. Drop painter, `seal_text` each box (alpha -> 255), `carry_text_across` copies non-zero-alpha
///    surface pixels at `bar.panel` top-left over `buffer`.
/// 6. Caret last, after carrying: carried boxes are opaque and would overwrite it. Clamped to
///    `bar.query.right - caret_width`; skipped if left of `bar.query.left`.
///
/// INVARIANT: query boxes are clipped to `bar.query` (`in_the_field`) before drawing, sealing and
/// carrying; a wider box would overwrite panel pixels with unrendered surface columns.
///
/// CONTRACT: `surface` is sized by `find_bar_surface_size` and zeroed before the call
/// (`src/ui/preview_window/paint.rs::paint_pin_find_bar`); `buffer` is `width * rows * 4` BGRA
/// premultiplied (`src/text/pin_chrome/primitives.rs::put`).
#[allow(clippy::too_many_arguments)] // One paint: buffer, width, palette, card, state, text surface, dpi.
pub(crate) fn paint_find_bar(
    buffer: &mut [u8],
    width: i32,
    palette: &ChromePalette,
    bar: &FindBar,
    state: &FindBarPaint,
    surface: &DibSurface,
    dpi: u32,
) {
    if bar.panel.bottom <= bar.panel.top || bar.panel.right <= bar.panel.left {
        return;
    }

    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let radius = (FIND_BAR_RADIUS * scale).max(1.0);
    let shadow = text_paint::scaled(FIND_BAR_SHADOW as i32, scale);
    let stroke = (FIND_BAR_MARK_STROKE * scale).max(1.0);
    let panel_color = palette.hover(0.05);

    // Shadow, opaque panel, hairline. Flat (no gradient) for the same reason
    // `src/text/pin_chrome/bubble.rs::paint_tooltip` is flat: a gradient behind the query shows a
    // band through the glyphs.
    fill_round_rect(
        buffer,
        width,
        RECT {
            top: bar.panel.top + shadow,
            bottom: bar.panel.bottom + shadow,
            ..bar.panel
        },
        radius,
        [0, 0, 0],
        [0, 0, 0],
        0.32,
    );
    // Panel is fully opaque: query/count runs are carried over it as opaque pixels (`seal_text` sets
    // alpha 255), and a translucent panel would show a band where a carried box differs from the panel
    // behind it.
    fill_round_rect(
        buffer,
        width,
        bar.panel,
        radius,
        panel_color,
        panel_color,
        1.0,
    );
    stroke_round_rect(
        buffer,
        width,
        bar.panel,
        radius,
        (1.0 * scale).round().max(1.0),
        palette.hover(0.32),
        1.0,
    );

    // A switched-on box carries the accent wash `FIND_BAR_ON_WASH` and its label/mark the accent ink.
    // The hover/press wash goes OVER the on-wash, in this order; `washed` (below) applies the same
    // order to a colour and must agree, because a switch label is drawn on `surface` against
    // `washed(...)` and carried across as an opaque box (`carry_text_across`).
    // `toward` is the opposite-end colour `src/text/pin_chrome/primitives.rs::ChromePalette::hover`
    // blends toward (white in dark themes, black in light).
    let toward = if palette.dark {
        [255, 255, 255]
    } else {
        [0, 0, 0]
    };
    let washed = |part: FindBarPart, on: bool| {
        let mut face = panel_color;
        if on {
            face = text_paint::blend(face, palette.accent, FIND_BAR_ON_WASH);
        }
        if state.pressed == Some(part) {
            face = text_paint::blend(face, toward, FIND_BAR_PRESSED_WASH);
        } else if state.hovered == Some(part) {
            face = text_paint::blend(face, toward, FIND_BAR_HOVER_WASH);
        }
        face
    };

    let switched = |part: FindBarPart| match part {
        FindBarPart::Case => state.case_sensitive,
        FindBarPart::WholeWord => state.whole_word,
        _ => false,
    };

    for (rect, part) in [
        (bar.case, FindBarPart::Case),
        (bar.whole_word, FindBarPart::WholeWord),
        (bar.previous, FindBarPart::Previous),
        (bar.next, FindBarPart::Next),
        (bar.close, FindBarPart::Close),
    ] {
        let on = switched(part);
        if on {
            fill_round_rect(
                buffer,
                width,
                rect,
                (radius * 0.5).max(1.0),
                palette.accent,
                palette.accent,
                FIND_BAR_ON_WASH,
            );
        }
        let amount = if state.pressed == Some(part) {
            Some(FIND_BAR_PRESSED_WASH)
        } else if state.hovered == Some(part) {
            Some(FIND_BAR_HOVER_WASH)
        } else {
            None
        };
        if let Some(amount) = amount {
            fill_round_rect(
                buffer,
                width,
                rect,
                (radius * 0.5).max(1.0),
                toward,
                toward,
                amount,
            );
        }
    }

    // Ink: accent when switched on or held pressed, else foreground.
    let ink_of = |part: FindBarPart| {
        if switched(part) || state.pressed == Some(part) {
            palette.accent
        } else {
            palette.foreground
        }
    };

    for (rect, part, pointing_up) in [
        (bar.previous, FindBarPart::Previous, true),
        (bar.next, FindBarPart::Next, false),
    ] {
        let center_x = (rect.left + rect.right) / 2;
        let center_y = (rect.top + rect.bottom) / 2;
        draw_step_mark(
            buffer,
            width,
            center_x,
            center_y,
            scale,
            ink_of(part),
            pointing_up,
        );
    }

    let close_center_x = (bar.close.left + bar.close.right) / 2;
    let close_center_y = (bar.close.top + bar.close.bottom) / 2;
    draw_cross(
        buffer,
        width,
        close_center_x,
        close_center_y,
        text_paint::scaled(FIND_BAR_CLOSE_SPAN, scale).max(4),
        stroke,
        ink_of(FindBarPart::Close),
    );

    // Text is drawn onto `surface` (GDI needs a DC), sealed, then carried across. `surface` is
    // `find_bar_surface_size` (card + tooltip row) and is zeroed before this call
    // (`src/ui/preview_window/paint.rs::paint_pin_find_bar`); GDI leaves alpha 0, hence `seal_text`.
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    let centered_top = |rect: RECT| rect.top + ((rect.bottom - rect.top - cell) / 2).max(0);
    let style = caption_style(palette.foreground);
    // Window-coordinate box -> `surface` coordinates (surface origin is `bar.panel` top-left;
    // `carry_text_across` maps it back).
    let on_the_surface = |rect: RECT| RECT {
        left: rect.left - bar.panel.left,
        top: rect.top - bar.panel.top,
        right: rect.right - bar.panel.left,
        bottom: rect.bottom - bar.panel.top,
    };
    // Clip every query box to `bar.query`: a glyph half outside the field is cut at the field edge
    // instead of drawn over the card's padding, and sealing/carrying uses this clipped box. A
    // full-run box would seal surface columns the field never showed and carry them over the panel
    // as a band.
    let in_the_field = |rect: RECT| RECT {
        left: rect.left.max(bar.query.left),
        top: rect.top.max(bar.query.top),
        right: rect.right.min(bar.query.right),
        bottom: rect.bottom.min(bar.query.bottom),
    };
    let mut painter = text_paint::RunPainter::new(surface, scale);
    // Window-coordinate boxes drawn on `surface`; only these are sealed and carried across. A box
    // wider than the ink (e.g. a whole button) would seal blank surface pixels (alpha 255, colour
    // 0) and carry them over the panel as black.
    let mut boxes: Vec<RECT> = Vec::new();

    // Prefix widths of the run (`measure_run`); empty query -> `[0]`. Read by the selection wash,
    // piece splitting and caret placement. A scrolled run's origin comes from `query_run`.
    let columns = if state.query.is_empty() {
        vec![0]
    } else {
        measure_run(surface, &style, &state.query, scale)
    };

    // Selection ends as character indices (not bytes; `char_index` clamps to char count). A
    // supplementary-plane char is one `char` and one column: `measure_run` folds its two UTF-16
    // units into one column.
    let characters = state.query.chars().count();
    let caret = char_index(&state.query, state.caret).min(characters);
    let anchor = char_index(&state.query, state.anchor).min(characters);
    let selected = (anchor != caret).then(|| (anchor.min(caret), anchor.max(caret)));

    let QueryRun { columns, origin } = query_run(bar, columns, caret, dpi);
    let measured = columns.last().copied().unwrap_or(0);
    let line_top = centered_top(bar.query);

    // Selection wash: painted into `buffer` first (under the carried text), then run pieces use the
    // same `wash` as their background on `surface`, so the carried box matches the wash.
    let wash = text_paint::blend(panel_color, palette.foreground, FIND_BAR_SELECTION_WASH);
    if let Some((from, to)) = selected {
        let box_ = in_the_field(RECT {
            left: origin + columns[from],
            top: line_top,
            right: origin + columns[to],
            bottom: line_top + cell,
        });
        if box_.right > box_.left {
            fill_box(buffer, width, box_, wash, 1.0);
        }
    }

    // Split the query at selection edges into pieces, each drawn over its own background (wash when
    // selected, panel colour otherwise) so run and wash agree on boundaries.
    if !state.query.is_empty() {
        let pieces: Vec<char> = state.query.chars().collect();
        let mut edges = vec![0usize, characters];
        if let Some((from, to)) = selected {
            edges.push(from);
            edges.push(to);
        }
        edges.sort_unstable();
        edges.dedup();

        for pair in edges.windows(2) {
            let (from, to) = (pair[0], pair[1]);
            if from >= to {
                continue;
            }

            let text: String = pieces[from..to].iter().collect();
            let left = origin + columns[from];
            // Origin stays at the piece's true column (may be left of the field for a scrolled run)
            // so glyphs align with `columns`; the clipped `box_` cuts anything outside the field.
            let box_ = in_the_field(RECT {
                left,
                top: line_top,
                right: origin + columns[to],
                bottom: line_top + cell,
            });
            if box_.right <= box_.left {
                continue;
            }
            let background = match selected {
                Some((start, end)) if start <= from && to <= end => wash,
                _ => panel_color,
            };
            painter.draw(
                &text,
                left - bar.panel.left,
                on_the_surface(box_),
                &style,
                palette.foreground,
                background,
            );
            boxes.push(box_);
        }
    }

    let count = count_text(state.current, state.total);
    let count_width = measure_text(surface, &style, &count, scale);
    // Count right-aligned at `bar.count.right` and grown leftwards, clamped at `bar.query.left`.
    // `find_bar_layout` sized the column to at least the measured count, so the clamp only bites
    // if the count outgrew the layout's measurement.
    let count_left = (bar.count.right - count_width).max(bar.query.left);
    let count_top = centered_top(bar.count);
    let count_box = RECT {
        left: count_left,
        top: count_top,
        right: bar.count.right,
        bottom: count_top + cell,
    };
    painter.draw(
        &count,
        count_left - bar.panel.left,
        on_the_surface(count_box),
        &style,
        palette.foreground,
        panel_color,
    );
    boxes.push(count_box);

    // Switch labels: box is the measured run clipped to the control's right edge (seal/carry box);
    // background `washed(part, switched(part))` matches the box fill above.
    for (rect, text, part) in [
        (bar.case, "Aa", FindBarPart::Case),
        (bar.whole_word, "W", FindBarPart::WholeWord),
    ] {
        let measured = measure_text(surface, &style, text, scale);
        let left = rect.left + ((rect.right - rect.left - measured) / 2).max(0);
        let top = centered_top(rect);
        let box_ = RECT {
            left,
            top,
            right: (left + measured).min(rect.right),
            bottom: top + cell,
        };
        painter.draw(
            text,
            left - bar.panel.left,
            on_the_surface(box_),
            &style,
            ink_of(part),
            washed(part, switched(part)),
        );
        boxes.push(box_);
    }

    // Hover tooltip for a switch: its own panel below the card at `bar.panel.bottom + gap`, centred
    // on the switch (clamped to `[0, width - panel_width]`), because the card has no room for a word
    // (`switch_tooltip`). Panel drawn directly into `buffer`; name drawn on `surface` in the
    // `tooltip_room` rows `find_bar_surface_size` reserves and carried across with the card text.
    let buffer_height = (buffer.len() / (width.max(1) as usize * 4)) as i32;
    if let Some(text) = state.hovered.and_then(switch_tooltip) {
        let anchor = if state.hovered == Some(FindBarPart::WholeWord) {
            bar.whole_word
        } else {
            bar.case
        };
        let (padding, gap, radius, shadow) = tooltip_shape(scale);
        let text_width = measure_text(surface, &style, &text, scale);
        let panel_width = (text_width + padding * 2).min(width.max(0));
        let panel_height = cell + padding;
        let top = bar.panel.bottom + gap;
        let left =
            ((anchor.left + anchor.right - panel_width) / 2).clamp(0, (width - panel_width).max(0));
        let panel = RECT {
            left,
            top,
            right: left + panel_width,
            bottom: top + panel_height,
        };

        // Skip a tooltip that does not fit the window buffer (`panel.bottom + shadow`) or the
        // surface row (`panel.bottom - bar.panel.top <= surface.height`): half a tooltip is worse
        // than none.
        if panel_width > 0
            && panel_height > 0
            && panel.bottom + shadow <= buffer_height
            && panel.bottom - bar.panel.top <= surface.height as i32
        {
            fill_round_rect(
                buffer,
                width,
                RECT {
                    top: panel.top + shadow,
                    bottom: panel.bottom + shadow,
                    ..panel
                },
                radius,
                [0, 0, 0],
                [0, 0, 0],
                0.32,
            );
            fill_round_rect(
                buffer,
                width,
                panel,
                radius,
                palette.hover(0.0),
                palette.hover(0.0),
                1.0,
            );
            stroke_round_rect(
                buffer,
                width,
                panel,
                radius,
                (1.0 * scale).round().max(1.0),
                palette.hover(0.30),
                1.0,
            );

            let name_top = panel.top + ((panel_height - cell) / 2).max(0);
            let name_box = RECT {
                left: panel.left + padding,
                top: name_top,
                right: (panel.left + padding + text_width.max(0)).min(panel.right),
                bottom: (name_top + cell).min(panel.bottom),
            };
            painter.draw(
                &text,
                name_box.left - bar.panel.left,
                on_the_surface(name_box),
                &style,
                palette.foreground,
                palette.hover(0.0),
            );
            boxes.push(name_box);
        }
    }

    drop(painter);

    // Seal every recorded box (alpha -> 255), then carry the surface over the card at `bar.panel`
    // top-left. Panel and marks already in `buffer` are untouched because `carry_text_across` only
    // copies non-zero-alpha pixels.
    for box_ in boxes {
        seal_text(surface, on_the_surface(box_));
    }

    carry_text_across(surface, buffer, width, bar.panel);

    // Caret: one column at `origin + columns[caret]`, drawn AFTER `carry_text_across` because carried
    // boxes are opaque and would overwrite it. Clamped to `bar.query.right - caret_width` and skipped
    // if left of `bar.query.left`, so it stays a column of the field (never over the count). With a
    // selection it stands at `caret`, the focus end where the next typed char lands.
    //
    // Vertical extent is the text line (`line_top .. line_top + cell`) inset by `inset` at top and
    // bottom. Drawn at full coverage in `palette.accent` only while `state.caret_lit` (blink is
    // clocked by the pin tick, not by a paint cadence: `src/ui/preview_window/text_find.rs::settle`
    // -> `the_caret_turned`).
    if state.caret_lit {
        let caret_width = text_paint::scaled(1, scale).max(1);
        let inset = text_paint::scaled(1, scale).max(1);
        let caret_x = (origin + columns.get(caret).copied().unwrap_or(measured))
            .min(bar.query.right - caret_width);
        if caret_x >= bar.query.left {
            fill_box(
                buffer,
                width,
                RECT {
                    left: caret_x,
                    top: line_top + inset,
                    right: caret_x + caret_width,
                    bottom: (line_top + cell - inset).max(line_top + inset + 1),
                },
                palette.accent,
                1.0,
            );
        }
    }
}

/// Character index of byte offset `byte` in `text`: count of `char_indices()` starts `< byte`.
/// A `byte` inside a multi-byte character resolves to the boundary before that character; past
/// the end resolves to the char count. Never panics; `Field`'s caret/anchor are char boundaries.
pub(super) fn char_index(text: &str, byte: usize) -> usize {
    text.char_indices().take_while(|(at, _)| *at < byte).count()
}

/// One up/down step chevron centred on integer pixel `(center_x, center_y)` as two
/// `src/text/pin_chrome/primitives.rs::stroke_segment` capsules sharing the apex (round join and
/// round caps). `thickness = (FIND_BAR_MARK_STROKE * scale).max(1.0)` is passed straight, not
/// divided by `FRAC_1_SQRT_2` as `src/text/pin_chrome/primitives.rs::draw_chevron` and
/// `::draw_cross` do.
fn draw_step_mark(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    scale: f32,
    color: [u8; 3],
    pointing_up: bool,
) {
    let (mark_width, mark_height) = step_mark_shape(scale);
    // Uniform thickness in every direction: no column-walk weight conversion is needed for
    // `stroke_segment` whereas `src/text/pin_chrome/primitives.rs::draw_chevron` halves its
    // thickness by `FRAC_1_SQRT_2`.
    let thickness = (FIND_BAR_MARK_STROKE * scale).max(1.0);

    for (far, apex) in step_mark_legs(center_x, center_y, mark_width, mark_height, pointing_up) {
        // Both legs share the apex point: the capsule join rounds it and free ends get round caps.
        stroke_segment(buffer, width, far, apex, thickness, color, 1.0);
    }
}

/// Step mark `(width, height)` at `scale`: `width = scaled(FIND_BAR_CHEVRON_WIDTH).max(6)`,
/// `height = scaled(FIND_BAR_CHEVRON_HEIGHT).max(2)` rounded up to the next even number.
///
/// WHY even: `step_mark_legs` centres on `center + 0.5`; an odd height puts the apex half a pixel
/// off a pixel centre and the join renders as two half-lit pixels.
pub(super) fn step_mark_shape(scale: f32) -> (i32, i32) {
    let width = text_paint::scaled(FIND_BAR_CHEVRON_WIDTH, scale).max(6);
    let height = text_paint::scaled(FIND_BAR_CHEVRON_HEIGHT, scale).max(2);
    (width, ((height + 1) / 2) * 2)
}

/// Two `(free end, apex)` leg endpoints for a chevron `width` x `height` centred on integer pixel
/// `(center_x, center_y)`.
///
/// Coordinates are `f32` pixel centres (`center + 0.5`): apex at `middle_y ∓ height/2`,
/// `middle_x`; free ends at `middle_x ± width/2`, `middle_y ± height/2` (pointing up: apex above).
/// With even `height` the apex/free ends land on x.5/y.5 (pixel centres) and the bounding box is
/// symmetric about the button centre. Do not re-centre on the drawn ink: the chevron's mass sits
/// toward its apex, so centring by the legs shifts the mark off the button's middle.
pub(super) fn step_mark_legs(
    center_x: i32,
    center_y: i32,
    width: i32,
    height: i32,
    pointing_up: bool,
) -> [((f32, f32), (f32, f32)); 2] {
    let (middle_x, middle_y) = (center_x as f32 + 0.5, center_y as f32 + 0.5);
    let half = width as f32 / 2.0;
    let reach = height as f32 / 2.0;
    let (apex_y, far_y) = if pointing_up {
        (middle_y - reach, middle_y + reach)
    } else {
        (middle_y + reach, middle_y - reach)
    };

    [
        ((middle_x - half, far_y), (middle_x, apex_y)),
        ((middle_x + half, far_y), (middle_x, apex_y)),
    ]
}

/// Set alpha to 255 across `rect` (clipped to `surface` bounds), undoing GDI's zero alpha so
/// `carry_text_across` copies the run's whole box. Same sealing as
/// `src/text/pin_chrome/bubble.rs::paint_tooltip` does for the caption tooltip name.
fn seal_text(surface: &DibSurface, rect: RECT) {
    // SAFETY: `surface` is shared-borrowed (no `&mut` alias to its pixels exists) and is a top-down
    // 32-bit DIB of `width * height * 4` bytes; the slice covers that exact range and is used only
    // inside this function (`src/text/pin_chrome/primitives.rs::surface_pixels` contract).
    let pixels = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };

    for y in rect.top.max(0)..rect.bottom.min(surface.height as i32) {
        for x in rect.left.max(0)..rect.right.min(surface.width as i32) {
            pixels[(y as usize * surface.width as usize + x as usize) * 4 + 3] = 255;
        }
    }
}

/// Composite `surface`'s non-zero-alpha pixels into `out` (`width`-stride BGRA premultiplied) at
/// `(panel.left + x, panel.top + y)`, skipping alpha 0 and clipping `out_x < 0 || out_y < 0 ||
/// out_x >= width` and buffer end.
///
/// CONTRACT: source pixels are premultiplied; after `seal_text` alpha is 255 inside text boxes
/// (so `over + under * (255 - 255) / 255 == over` replaces the destination) and 0 elsewhere
/// (skipped); `pixel[3]` is set to 255. Same compositing as
/// `src/text/pin_chrome/bubble.rs::composite_text_into`, anchored at `panel` top-left. `panel` is
/// `bar.panel`; tooltip name rows in the extra `tooltip_room` surface height land below the card.
fn carry_text_across(surface: &DibSurface, out: &mut [u8], width: i32, panel: RECT) {
    // SAFETY: `surface` is shared-borrowed and unchanged during the read; `surface_pixels` exposes
    // a top-down 32-bit DIB of `width * height * 4` bytes, covered exactly by this slice.
    let source = unsafe {
        std::slice::from_raw_parts(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };

    for y in 0..surface.height as i32 {
        for x in 0..surface.width as i32 {
            let from = (y as usize * surface.width as usize + x as usize) * 4;
            let alpha = source[from + 3] as u32;
            if alpha == 0 {
                continue;
            }

            let (out_x, out_y) = (panel.left + x, panel.top + y);
            if out_x < 0 || out_y < 0 || out_x >= width {
                continue;
            }
            let to = (out_y as usize * width as usize + out_x as usize) * 4;
            if to + 4 > out.len() {
                continue;
            }

            let pixel = &mut out[to..to + 4];
            for channel in 0..3 {
                let over = source[from + channel] as u32;
                let under = pixel[channel] as u32;
                pixel[channel] = (over + (under * (255 - alpha)) / 255).min(255) as u8;
            }
            pixel[3] = 255;
        }
    }
}
