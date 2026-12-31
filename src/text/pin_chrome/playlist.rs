//! Playlist band under a pinned sound's card: rows of the pin's walk drawn in the card's window and
//! palette, as a band below the card rather than a separate window.
//!
//! WHY: band, not panel — opening the band leaves the card box (`pin.content`) untouched and the
//! window grows below it: `src/ui/preview_window/pin_lifecycle.rs::PinnedPreview::window_box` appends
//! `src/ui/preview_window/pin_playlist.rs::playlist_rows` below
//! `src/ui/preview_window/pin_model.rs::pinned_window_box_of`. A row costs window rows the card
//! never reaches.
//!
//! INVARIANT: the band is painted fully opaque (theme page, alpha 255). A layered window
//! (`WS_EX_LAYERED`, `src/ui/preview_window/pin_real_window.rs::real_pin_style`) is hit-tested and
//! composited by pixel alpha, so a transparent band pixel is a press that falls through to the
//! listing behind the pin.
//!
//! Everything here is band-local (box, fitting rows, hit-test math) and never queries pin state:
//! rows are built by `src/ui/preview_window/pin_playlist.rs::PinPlaylist::hold_the_walk` (when the
//! walk order moves or a probe reading lands); where the band sits in the window is the caller's
//! business.

use super::caption::fit_title;
use super::primitives::{
    draw_cross, fill_box, fill_ring, fill_round_rect, measure_run, stroke_round_rect,
    stroke_segment, ChromePalette, GLYPH_STROKE_PIXELS,
};
use crate::readers::audio_track::{self, Probed};
use crate::text::audio_preview;
use crate::text::text_paint::{self, DibSurface};
use std::path::Path;
use windows::Win32::Foundation::RECT;

/// One band row: two text lines at left (`name`, `facts`) and an optional `clock` at right.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct PlaylistRow {
    /// `Path::file_stem()` (lossy); empty when the path has no stem. Extension omitted: the facts
    /// line's `Format` fact already names it.
    pub(crate) name: String,
    /// Facts from `src/text/audio_preview/card.rs::facts_of` when probed, else extension + size.
    /// Inks follow `src/text/audio_preview/page.rs::fact_runs`: `Format` -> `palette.number`,
    /// `Reading` -> `palette.foreground`, `Note` -> muted (`MUTED_INK`); ` · ` separator -> muted.
    pub(crate) facts: Vec<audio_preview::Fact>,
    /// `src/text/audio_preview/card.rs::clock` of `Track::duration`; `None` when unprobed or the
    /// file states no duration (clock column stays blank, no dash).
    pub(crate) clock: Option<String>,
}

/// Band-local geometry shared by paint and hit-testing: row band bounds, row height, search pill
/// box and columns, text/name/facts/clock columns, optional scrollbar track.
///
/// Built by `playlist_layout`; paint (`paint_playlist`, `paint_search`) and press/hover hit-tests
/// read the same struct, so drawn and answered geometry cannot drift.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct PlaylistLayout {
    pub(crate) width: i32,
    pub(crate) row_height: i32,
    /// Top of the rows band in band-local y: `pad.min(height)`.
    pub(crate) rows_top: i32,
    /// Bottom of the rows band in band-local y: `(height - pad).max(rows_top)`. Rows reach the
    /// band's bottom pad; the search pill floats over the last rows rather than taking a strip.
    pub(crate) rows_bottom: i32,
    /// Whole rows that fit in `rows_top..rows_bottom`: `(rows_bottom - rows_top) / row_height`, >= 0.
    pub(crate) visible: i32,
    /// Top row of the search pill: `search_field_top(height, scale)` =
    /// `(height - pad - search).max(pad.min(height))`. Anchored to the band bottom; floats over the
    /// last rows rather than occupying a reserved strip.
    ///
    /// The pill is filled with page blended `SEARCH_INK` toward foreground, outlined
    /// `palette.hover(SEARCH_EDGE_INK)`, rounded to half its height; its columns hold mark, query, ×.
    pub(crate) search_top: i32,
    /// Pill bottom row: `(search_top + search).min(rows_bottom).max(search_top)`; equals `rows_bottom`
    /// under current constants, so a short band yields a shorter pill.
    pub(crate) search_bottom: i32,
    /// Pill left column: `pad.min(width)`.
    pub(crate) search_left: i32,
    /// Pill right column (exclusive): `(width - pad).max(search_left)`.
    pub(crate) search_right: i32,
    /// Left column of the search mark's square: `search_left + search_pad`.
    pub(crate) search_mark: i32,
    /// Query start column: `(search_mark + mark + mark_gap).min(search_right)`. Presses measure query
    /// indices from this column (`search_index_at`), so the mark is never part of the query.
    pub(crate) search_text_left: i32,
    /// Query end column (exclusive): `(search_close_left - mark_gap).max(search_text_left)` — right
    /// pad, clear-× square and mark gap are taken off so text never runs under the ×.
    pub(crate) search_text_right: i32,
    /// Clear-× square columns `[search_close_left, search_close_right)`: `close_right = (search_right -
    /// search_pad).max(search_text_left)`, `close_left = (close_right - scaled(SEARCH_CLOSE_PIXELS))
    /// .max(search_text_left)`. `search_close_holds` widens the hit zone to `search_right`.
    pub(crate) search_close_left: i32,
    pub(crate) search_close_right: i32,
    /// Row text start column: `pad + stripe + gap` (gap = `SCROLLBAR_GAP_PIXELS` scaled); the stripe
    /// column is reserved on every row, drawn only on `showing`.
    pub(crate) text_left: i32,
    /// Name column exclusive right bound: `(drawn_left - name_gap).max(text_left)`, where `drawn_left`
    /// is `clock_origin` of the widest clock (`CLOCK_REFERENCE`) in the clock column — one cut for
    /// every row regardless of that row's own clock length. `widest_clock` returning `None` falls back
    /// to `clock_left`.
    pub(crate) name_right: i32,
    /// Facts line exclusive right bound: `(clock_left - clock_gap).max(text_left)`.
    pub(crate) facts_right: i32,
    /// Clock column left: `(clock_right - clock).max(text_left)`.
    pub(crate) clock_left: i32,
    /// Clock column right (exclusive): `(width - margin).max(text_left)`; `margin` = `pad`, or
    /// `TRACK_MARGIN + SCROLLBAR + gap` (scaled) when scrolling.
    pub(crate) clock_right: i32,
    /// Scrollbar track columns `(track_left, track_right)` = `[width - TRACK_MARGIN - bar, width -
    /// TRACK_MARGIN)`, `Some` only when `rows > visible` (anything to scroll).
    pub(crate) track: Option<(i32, i32)>,
}

/// Paint input: layout plus row slice, filter positions, scroll and row highlights/marquees.
pub(crate) struct PlaylistBand<'a> {
    pub(crate) layout: PlaylistLayout,
    /// All rows in display order; `showing`, `picked`, `named` and `scrolled` hold row indices into
    /// this slice.
    pub(crate) rows: &'a [PlaylistRow],
    /// Row indices the query lets through, in display order; scroll (`first`), scrollbar and hit tests
    /// count positions in this slice, while highlights/marquees stay row indices.
    pub(crate) shown: &'a [usize],
    /// First drawn position (index into `shown`); scroll counts positions. `paint_playlist` clamps it
    /// to `shown.len()`.
    pub(crate) first: usize,
    /// Number of positions in `shown`; `playlist_thumb` measures the scrollbar against this.
    pub(crate) total: usize,
    /// Row index the pin is showing; carries the accent stripe at the row's left edge.
    pub(crate) showing: Option<usize>,
    /// Row index the hand picked; row washed `palette.hover(ROW_WASH)`. Wins over `named`.
    pub(crate) picked: Option<usize>,
    /// Row index a right-click named while the card's context menu is up: washed
    /// `palette.hover(ROW_NAMED_WASH)` (half `ROW_WASH`) so the file the menu's three hand-off rows
    /// (Open in Default App / Open With... / Open Path) target stays visible. Cleared when the menu
    /// closes (`src/ui/preview_window/pin_playlist.rs::forget_the_row_a_menu_named`, called from
    /// `pin_menu` close/dismiss/hand-off exits; `name_the_row_a_menu_is_over` calls it only on a
    /// miss).
    pub(crate) named: Option<usize>,
    /// `(row_index, offset_px)` names currently scrolled: `offset_px` is how far the name shifts left
    /// (`origin = box.left - offset`). Covers the four rows `set_the_marquee` travels (hovered, picked,
    /// showing, menu-named); a released name stays until it winds home.
    /// XREF: `src/ui/preview_window/pin_playlist.rs::set_the_marquee`.
    pub(crate) scrolled: &'a [(usize, i32)],
    /// Search pill state; `None` skips `paint_search`.
    pub(crate) search: Option<PlaylistSearch<'a>>,
    /// Message drawn in muted facts style when a query hides every row; caller passes `NO_MATCHES`
    /// only when `shown` is empty and `rows` is non-empty.
    pub(crate) note: Option<&'a str>,
}

/// Search pill state as paint reads it: query text, caret/selection (byte offsets), focus, caret
/// blink phase and slide share.
///
/// No placeholder flag: `paint_search` draws the placeholder exactly when `text.is_empty()`.
pub(crate) struct PlaylistSearch<'a> {
    pub(crate) text: &'a str,
    /// Byte offset on a UTF-8 char boundary (as `src/ui/preview_window/text_find_field.rs::Field`
    /// keeps it); clamped to `text.len()` before slicing.
    pub(crate) caret: usize,
    /// Selected byte offsets `(start, end)` on char boundaries, ordered (`start <= end`), as
    /// `Field::selection` returns. Wash is drawn only while `focused`; keys that cut text act on this
    /// range. XREF: `src/ui/preview_window/text_find_field.rs::Field::selection`.
    pub(crate) selection: Option<(usize, usize)>,
    /// Whether the field holds the caret: draws the caret (with `caret_lit`) and enables the selection
    /// wash.
    pub(crate) focused: bool,
    /// Caret blink phase (`src/ui/preview_window/text_find_field.rs::CaretBlink::lit`): caret bar is
    /// drawn only when `focused && caret_lit`; interval from
    /// `src/ui/preview_window/text_find.rs::caret_blink`.
    pub(crate) caret_lit: bool,
    /// Portion of the pill in sight: `0.0` parked below `search_bottom`, `1.0` fully at `search_top`.
    /// `painted_field_top` shifts the pill down by `(1 - slide) * pill_height`; `paint_search` then
    /// repaints `search_bottom..field.bottom` with page, so the pill slides under the band's bottom
    /// edge. XREF: `src/ui/preview_window/pin_playlist.rs::slide_the_search_by`.
    pub(crate) slide: f32,
}

/// Row indices whose `name` contains `query.trim().to_lowercase()` (Unicode-lowercased substring), in
/// input order.
///
/// Only `name` is matched — never `facts` or `clock`. Empty or whitespace-only query returns all
/// indices.
pub(crate) fn playlist_shown(rows: &[PlaylistRow], query: &str) -> Vec<usize> {
    let needle = query.trim().to_lowercase();
    if needle.is_empty() {
        return (0..rows.len()).collect();
    }

    rows.iter()
        .enumerate()
        .filter(|(_, row)| row.name.to_lowercase().contains(&needle))
        .map(|(at, _)| at)
        .collect()
}

/// Row height in physical px: `scaled(ROW_PIXELS)` with scale sanitized via `DpiScale::from_factor`,
/// min 1 (44 logical px = two text lines + padding).
pub(crate) fn playlist_row_height(scale: f32) -> i32 {
    let scale = super::primitives::DpiScale::from_factor(scale).factor();
    text_paint::scaled(ROW_PIXELS as i32, scale).max(1)
}

/// Pointer reach around the search pill in physical px: `scaled(REACH_PIXELS)` (min 0).
///
/// WHY: the pill sits at the band's bottom edge, reached from below or beside the window; without
/// overshoot a pointer landing a few pixels short never summons it. `hover_at_the_band` computes
/// `near` as x in `-reach..width + reach` and y in `field_top - reach..height + reach`; row hits stay
/// inside the band rect. XREF: `src/ui/preview_window/pin_playlist.rs::hover_at_the_band`.
pub(crate) fn playlist_reach(scale: f32) -> i32 {
    let scale = super::primitives::DpiScale::from_factor(scale).factor();
    text_paint::scaled(REACH_PIXELS as i32, scale).max(0)
}

/// Top row of the search pill in band-local y: `(height - pad - search).max(pad.min(height))` with
/// `pad` and `search` scaled and floored at 0.
///
/// Pill is anchored to the band bottom and floats over the last rows. Pure in `height`/`scale` so
/// `src/ui/preview_window/pin_playlist.rs::hover_at_the_band` can probe it without rows or a layout.
pub(crate) fn search_field_top(height: i32, scale: f32) -> i32 {
    let scale = super::primitives::DpiScale::from_factor(scale).factor();
    let pad = text_paint::scaled(PAD_PIXELS as i32, scale).max(0);
    let search = text_paint::scaled(SEARCH_PIXELS as i32, scale).max(0);

    (height - pad - search).max(pad.min(height))
}

/// Snap a band height to whole rows: `2 * pad + rows * row_height`, `rows = ((room + row / 2) / row).max(1)`,
/// `room = (height - 2 * pad).max(0)`. Rounds to nearest row, minimum 1 row.
///
/// INVARIANT: band bottom is a row bottom (plus bottom pad), so a drag never leaves a half row at the
/// window bottom. Used by `toggle` (floor/ceiling/chosen) and `drag` (floor/final) in
/// `src/ui/preview_window/pin_playlist.rs`.
pub(crate) fn snapped_playlist_height(height: i32, scale: f32) -> i32 {
    let scale = super::primitives::DpiScale::from_factor(scale).factor();
    let pad = text_paint::scaled(PAD_PIXELS as i32, scale).max(0);
    let row = playlist_row_height(scale);
    let room = (height - 2 * pad).max(0);
    // Round to nearest row, not down: a drag half a row past its last whole row asks for that row.
    // `.max(1)` keeps the band at least one row tall.
    let rows = ((room + row / 2) / row).max(1);

    2 * pad + rows * row
}

/// Top row (band-local) the search pill is drawn at for a slide share: `search_top + round((1 -
/// slide.clamp(0.0, 1.0)) * (search_bottom - search_top))`.
///
/// `slide == 1.0` -> `search_top`; `0.0` -> `search_bottom` (below the visible strip). Rows are not
/// clipped here: `paint_search` draws the pill at this row and repaints `search_bottom..` with page
/// to clip it. XREF: `paint_search`.
fn painted_field_top(layout: &PlaylistLayout, slide: f32) -> i32 {
    let out = ((1.0 - slide.clamp(0.0, 1.0)) * (layout.search_bottom - layout.search_top) as f32)
        .round() as i32;

    layout.search_top + out
}

/// Two stacked line rects for a row: name cell (`NAME_LEVEL`) above facts cell (`FACTS_PIXELS`),
/// vertically centred as a pair in `row_height` (integer division, clamped >= 0). Right edges clamp
/// to >= `text_left`.
fn line_boxes(layout: &PlaylistLayout, row_top: i32, scale: f32) -> (RECT, RECT) {
    let name_cell = text_paint::scaled(text_paint::LEVEL_FONT_PIXELS[NAME_LEVEL as usize], scale);
    let facts_cell = text_paint::scaled(FACTS_PIXELS as i32, scale);
    let top = row_top + ((layout.row_height - name_cell - facts_cell) / 2).max(0);

    (
        RECT {
            left: layout.text_left,
            top,
            right: layout.name_right.max(layout.text_left),
            bottom: top + name_cell,
        },
        RECT {
            left: layout.text_left,
            top: top + name_cell,
            right: layout.facts_right.max(layout.text_left),
            bottom: top + name_cell + facts_cell,
        },
    )
}

/// Band layout for a `width x height` box at `scale` with `rows` total positions: pads, row height,
/// visible row count, row/search columns, clock column and optional scrollbar track.
///
/// `scale` is sanitized via `DpiScale::from_factor`; every constant is logical px scaled by
/// `text_paint::scaled` and clamped (min 0, bar min 1). Columns clamp so degenerate small sizes still
/// give valid half-open rects.
pub(crate) fn playlist_layout(width: i32, height: i32, scale: f32, rows: usize) -> PlaylistLayout {
    let scale = super::primitives::DpiScale::from_factor(scale).factor();
    let pad = text_paint::scaled(PAD_PIXELS as i32, scale).max(0);
    let row_height = playlist_row_height(scale);
    let stripe = text_paint::scaled(STRIPE_PIXELS as i32, scale).max(0);
    let bar = text_paint::scaled(SCROLLBAR_PIXELS as i32, scale).max(1);
    let gap = text_paint::scaled(SCROLLBAR_GAP_PIXELS as i32, scale).max(0);
    let track_margin = text_paint::scaled(TRACK_MARGIN_PIXELS as i32, scale).max(0);
    let clock = text_paint::scaled(CLOCK_PIXELS as i32, scale).max(0);
    let clock_gap = text_paint::scaled(CLOCK_GAP_PIXELS as i32, scale).max(0);
    let name_gap = text_paint::scaled(NAME_GAP_PIXELS as i32, scale).max(0);

    let search = text_paint::scaled(SEARCH_PIXELS as i32, scale).max(0);
    let mark = text_paint::scaled(SEARCH_MARK_PIXELS as i32, scale).max(0);
    let search_pad = text_paint::scaled(SEARCH_PAD_PIXELS as i32, scale).max(0);
    let mark_gap = text_paint::scaled(SEARCH_MARK_GAP_PIXELS as i32, scale).max(0);

    let rows_top = pad.min(height);
    // Rows own the band down to the bottom pad; the search pill floats over the last rows rather
    // than reserving a strip (see `paint_search`, `snapped_playlist_height`).
    let rows_bottom = (height - pad).max(rows_top);
    // Pill height is fixed `SEARCH_PIXELS` scaled, anchored to the band bottom via `search_field_top`;
    // a shorter band yields a shorter pill (`search_bottom` clamps to `rows_bottom`).
    let search_top = search_field_top(height, scale);
    let search_bottom = (search_top + search).min(rows_bottom).max(search_top);
    let search_left = pad.min(width);
    let search_right = (width - pad).max(search_left);
    // ORDER: mark at `search_mark`; query starts after mark + `SEARCH_MARK_GAP_PIXELS` (clamped to
    // `search_right`). A press on the mark column names offset 0, never a query character.
    let search_mark = search_left + search_pad;
    let search_text_left = (search_mark + mark + mark_gap).min(search_right);
    // Clear × sits at the pill's right pad inset: `close_right = search_right - search_pad`,
    // `close_left = close_right - scaled(SEARCH_CLOSE_PIXELS)`, `text_right = close_left - mark_gap`;
    // all three clamp to >= `search_text_left` so a narrow pill collapses cleanly.
    let close = text_paint::scaled(SEARCH_CLOSE_PIXELS as i32, scale).max(0);
    let search_close_right = (search_right - search_pad).max(search_text_left);
    let search_close_left = (search_close_right - close).max(search_text_left);
    let search_text_right = (search_close_left - mark_gap).max(search_text_left);
    let visible = ((rows_bottom - rows_top) / row_height).max(0);
    let scrolling = rows.saturating_sub(visible as usize) > 0;
    // Track sits on the window's right edge: `track_right = width - TRACK_MARGIN`,
    // `track_left = track_right - SCROLLBAR_PIXELS` (both scaled).
    let track_right = (width - track_margin).max(0);
    let track_left = (track_right - bar).max(0);
    // Right margin given up by rows/text: `pad` when all rows fit; when scrolling it is
    // `width - track_left + gap` (= TRACK_MARGIN + bar + gap for normal widths): the bar stands on the
    // window edge and the rows stop `gap` before `track_left`.
    let margin = if scrolling {
        width - track_left + gap
    } else {
        pad
    };

    let text_left = pad + stripe + gap;
    let clock_right = (width - margin).max(text_left);
    let clock_left = (clock_right - clock).max(text_left);
    // Cut the name against the widest clock's drawn left edge (`CLOCK_REFERENCE` via `widest_clock`),
    // not the clock column's left edge (which leaves a gap for shorter clocks). `widest_clock` `None`
    // (measure failed) falls back to `clock_left`.
    let drawn_left = widest_clock(scale).map_or(clock_left, |widest| {
        clock_origin(clock_right, clock_left, widest)
    });

    PlaylistLayout {
        width,
        row_height,
        rows_top,
        rows_bottom,
        visible,
        search_top,
        search_bottom,
        search_left,
        search_right,
        search_mark,
        search_text_left,
        search_text_right,
        search_close_left,
        search_close_right,
        text_left,
        name_right: (drawn_left - name_gap).max(text_left),
        facts_right: (clock_left - clock_gap).max(text_left),
        clock_left,
        clock_right,
        track: scrolling.then_some((track_left, track_right)),
    }
}

/// Maximum scroll offset in positions: `rows.saturating_sub(visible)`; 0 when all rows fit.
pub(crate) fn playlist_scroll_max(rows: usize, visible: usize) -> usize {
    rows.saturating_sub(visible)
}

/// Resize handle edge of the band/window; the band is the only part of a pinned sound's window that
/// resizes (the card box is fixed and never stretched).
///
/// Neither edge strip picks a row (`PAD_PIXELS` > `EDGE_PIXELS`, so rows are drawn inside them).
/// XREF: `src/ui/preview_window/pin_playlist.rs::press` / `drag`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum PlaylistEdge {
    /// Window's first `scaled(EDGE_PIXELS)` rows (above the band): drag up grows the band and shifts
    /// `pin.content` up with it (`drag` adds `resize.height - height` to content top/bottom), keeping
    /// the window's bottom edge fixed.
    Top,
    /// Window's last `scaled(EDGE_PIXELS)` rows (`top + height - edge..top + height`): drag down grows
    /// the band; nothing above moves, window bottom moves down.
    Bottom,
}

/// Which band/window edge window row `y` is on, or `None` inside the band.
///
/// `top` is the band's top row in window coords; band bottom = `top + height`. `Top` matches window
/// rows `0..edge` (window top, i.e. the card's button strip region — caller exempts window buttons);
/// `Bottom` matches `top + height - edge..top + height`.
pub(crate) fn playlist_edge_at(top: i32, height: i32, scale: f32, y: i32) -> Option<PlaylistEdge> {
    let edge = text_paint::scaled(EDGE_PIXELS as i32, scale).max(1);
    let bottom = top + height;

    if (0..edge).contains(&y) {
        return Some(PlaylistEdge::Top);
    }
    if (bottom - edge..bottom).contains(&y) {
        return Some(PlaylistEdge::Bottom);
    }

    None
}

/// Position (index into `shown`) at band-local `y`, or `None` for pad rows, rows past `visible`, or
/// `scroll + step >= rows`.
///
/// `scroll` = first visible position, `rows` = total positions; returns a position, not a row index
/// (callers map through `shown`).
pub(crate) fn playlist_row_at(
    layout: &PlaylistLayout,
    scroll: usize,
    rows: usize,
    y: i32,
) -> Option<usize> {
    if y < layout.rows_top || y >= layout.rows_bottom || layout.row_height <= 0 {
        return None;
    }

    let step = ((y - layout.rows_top) / layout.row_height) as usize;
    let index = scroll + step;

    (step < layout.visible.max(0) as usize && index < rows).then_some(index)
}

/// Step/end jump in positions: returns `Some((picked_position, scroll))`, or `None` when `rows == 0`.
///
/// Start row for a step: `picked.or(showing).unwrap_or(scroll)` clamped to `rows - 1`; ends clamp
/// rather than wrap. `to_the_end` jumps to `rows - 1` when `direction >= 0`, else 0 (`Home`/`End`),
/// not a relative step. Scroll keeps `picked` in sight as a whole row and does not move back below the
/// current scroll unnecessarily. XREF: `src/ui/preview_window/pin_playlist.rs::jump_the_pick` /
/// `step_the_pick`.
pub(crate) fn playlist_step_pick(
    picked: Option<usize>,
    showing: Option<usize>,
    scroll: usize,
    rows: usize,
    visible: usize,
    direction: i32,
    to_the_end: bool,
) -> Option<(usize, usize)> {
    let last = rows.checked_sub(1)?;
    let from = picked.or(showing).unwrap_or(scroll).min(last);
    let picked = if to_the_end {
        if direction >= 0 {
            last
        } else {
            0
        }
    } else {
        (from as i32 + direction).clamp(0, last as i32) as usize
    };
    let scroll = scroll
        .min(picked)
        .max((picked + 1).saturating_sub(visible.max(1)));

    Some((picked, scroll))
}

/// Scrollbar thumb `(top, bottom)` in band-local y: height = `room * visible / total` with
/// `visible = layout.visible.max(1)`, `total = rows.max(visible)`, min `max(row_height / 2, 2)`, capped
/// at `room`; top slides over `room - height` by `scroll / scroll_max`.
pub(crate) fn playlist_thumb(layout: &PlaylistLayout, scroll: usize, rows: usize) -> (i32, i32) {
    let room = (layout.rows_bottom - layout.rows_top).max(1);
    let visible = layout.visible.max(1) as usize;
    let total = rows.max(visible);

    let height = ((room as i64 * visible as i64) / total as i64) as i32;
    let height = height.max((layout.row_height / 2).max(2)).min(room);
    let travel = (room - height).max(0);
    let max = playlist_scroll_max(rows, visible).max(1);
    let top = layout.rows_top + (travel * scroll.min(max) as i32) / max as i32;

    (top, top + height)
}

/// Inverse of `playlist_thumb`: scroll position a thumb dragged to `top` means, rounded to nearest
/// (`(carried * max + travel / 2) / travel`, `carried` clamped to `0..=travel`). Returns 0 when
/// `travel <= 0` or `max == 0` (all rows fit / no bar).
pub(crate) fn playlist_scroll_at(layout: &PlaylistLayout, rows: usize, top: i32) -> usize {
    let room = (layout.rows_bottom - layout.rows_top).max(1);
    let visible = layout.visible.max(1) as usize;
    let max = playlist_scroll_max(rows, visible);
    let (thumb_top, thumb_bottom) = playlist_thumb(layout, 0, rows);
    let travel = room - (thumb_bottom - thumb_top);

    if travel <= 0 || max == 0 {
        return 0;
    }

    let carried = (top - layout.rows_top).clamp(0, travel);
    ((carried as i64 * max as i64 + (travel as i64 / 2)) / travel as i64) as usize
}

/// Grab offset inside the thumb for a press at `y`: `y - thumb_top` when on the thumb, else the
/// thumb's midpoint (a press on the track jumps the thumb centre to the pointer, keeping this offset).
pub(crate) fn playlist_thumb_grab(
    layout: &PlaylistLayout,
    scroll: usize,
    rows: usize,
    y: i32,
) -> i32 {
    let (thumb_top, thumb_bottom) = playlist_thumb(layout, scroll, rows);

    if (thumb_top..thumb_bottom).contains(&y) {
        return y - thumb_top;
    }

    (thumb_bottom - thumb_top) / 2
}

/// Vertical span of the search pill `(search_top, search_bottom)`, band-local rows (half-open).
pub(crate) fn search_box(layout: &PlaylistLayout) -> (i32, i32) {
    (layout.search_top, layout.search_bottom)
}

/// Whether band-local `(x, y)` is inside the search pill: x in `[search_left, search_right)`, y in
/// `[search_top, search_bottom)` (half-open).
pub(crate) fn search_field_holds(layout: &PlaylistLayout, x: i32, y: i32) -> bool {
    let (top, bottom) = search_box(layout);

    (layout.search_left..layout.search_right).contains(&x) && (top..bottom).contains(&y)
}

/// Whether band-local `(x, y)` hits the clear ×: x in `[search_close_left, search_right)`, y in the
/// pill's `[search_top, search_bottom)`.
///
/// Hit zone covers the × square plus the pill's right pad (`search_close_right..search_right`); rows
/// span the whole pill height, not a small square around the mark. XREF: `paint_search` draws the ×
/// centred in `[search_close_left, search_close_right)`.
pub(crate) fn search_close_holds(layout: &PlaylistLayout, x: i32, y: i32) -> bool {
    let (top, bottom) = search_box(layout);

    (layout.search_close_left..layout.search_right).contains(&x) && (top..bottom).contains(&y)
}

/// Query start column; alias for `layout.search_text_left` (past mark + mark gap).
fn search_text_left(layout: &PlaylistLayout) -> i32 {
    layout.search_text_left
}

/// Byte offset (on a char boundary) in `text` named by band-local column `x`: measures prefix
/// columns of `text` at facts style/scale and picks the boundary via
/// `src/text/pin_chrome/find_bar.rs::index_at_column` from `search_text_left`. Empty text returns 0;
/// a char index past the end maps to `text.len()`.
pub(crate) fn search_index_at(layout: &PlaylistLayout, text: &str, x: i32, scale: f32) -> usize {
    search_index_at_with(
        layout,
        text,
        x,
        super::primitives::DpiScale::from_factor(scale),
        &super::primitives::GdiTextMeasurer,
    )
}

/// Testable core of `search_index_at`: `scale` is a `DpiScale`, text measured through `measurer` at
/// `facts_scale(scale.factor())`. Returns a byte offset on a char boundary.
pub(super) fn search_index_at_with(
    layout: &PlaylistLayout,
    text: &str,
    x: i32,
    scale: super::primitives::DpiScale,
    measurer: &impl super::primitives::TextMeasurer,
) -> usize {
    if text.is_empty() {
        return 0;
    }

    let columns = measurer.measure_run(
        &facts_style(),
        text,
        super::primitives::DpiScale::from_factor(facts_scale(scale.factor())),
    );
    let character = super::find_bar::index_at_column(&columns, layout.search_text_left, x);

    text.char_indices()
        .nth(character)
        .map_or(text.len(), |(at, _)| at)
}

/// Whether band-local `(x, y)` hits the scrollbar hit zone: `track.is_some()`, x in
/// `[clock_right - 1, width)`, y in `[rows_top, rows_bottom)`.
///
/// Hit zone is far wider than the painted bar: from the clock column's exclusive right edge minus one
/// pixel to the window's right edge (covers gap, bar and `TRACK_MARGIN_PIXELS`); nothing else is
/// painted there. XREF: `src/ui/preview_window/pin_playlist.rs::press`.
pub(crate) fn playlist_track_holds(layout: &PlaylistLayout, x: i32, y: i32) -> bool {
    layout.track.is_some()
        && x >= layout.clock_right - 1
        && x < layout.width
        && y >= layout.rows_top
        && y < layout.rows_bottom
}

/// Marquee metrics for a name in `room` px: `Some((travel, advance))` where
/// `travel = measured_width - room` and `advance = (measured_width / char_count).max(1)`, both
/// physical px; `None` when `room <= 0`, `name` is empty, or the name fits (`travel <= 0`).
///
/// Computed once when a row joins the travelling set (`set_the_marquee`), not per frame.
pub(crate) fn name_travel(name: &str, room: i32, scale: f32) -> Option<(i32, i32)> {
    name_travel_with(
        name,
        room,
        super::primitives::DpiScale::from_factor(scale),
        &super::primitives::GdiTextMeasurer,
    )
}

/// Testable core of `name_travel`: `scale` is a `DpiScale`, width measured through `measurer` at
/// `name_style()`.
pub(super) fn name_travel_with(
    name: &str,
    room: i32,
    scale: super::primitives::DpiScale,
    measurer: &impl super::primitives::TextMeasurer,
) -> Option<(i32, i32)> {
    if room <= 0 || name.is_empty() {
        return None;
    }

    let total = measurer.measure_width(&name_style(), name, scale);
    let travel = total - room;
    if travel <= 0 {
        return None;
    }

    let characters = name.chars().count().max(1) as i32;

    Some((travel, (total / characters).max(1)))
}

/// Paint the whole band surface: page fill, top hairline (`round(scale).max(1)` px), rows
/// (wash/stripe/name/facts/clock), optional no-match note, scrollbar, then the search pill; finally
/// seals alpha to 255 inside every box GDI wrote (`boxes`).
///
/// CONTRACT: caller owns a band-sized `DibSurface` and copies the result across (see
/// `src/ui/preview_window/pin_playlist.rs::paint_the_band`). The alpha seal is required because GDI
/// leaves alpha 0 in its runs and the band must be opaque (layered-window hit test).
pub(crate) fn paint_playlist(
    surface: &DibSurface,
    palette: &ChromePalette,
    band: &PlaylistBand,
    scale: f32,
) {
    let width = surface.width as i32;
    let height = surface.height as i32;
    if width <= 0 || height <= 0 {
        return;
    }

    let layout = band.layout;
    let pixels = unsafe {
        std::slice::from_raw_parts_mut(
            surface.bits(),
            surface.width as usize * surface.height as usize * 4,
        )
    };

    let page = palette.background;
    let wash = palette.hover(ROW_WASH);
    // Menu-named row wash = half the pick's lift (`ROW_NAMED_WASH` 0.05 vs `ROW_WASH` 0.10).
    let named_wash = palette.hover(ROW_NAMED_WASH);
    let whole = RECT {
        left: 0,
        top: 0,
        right: width,
        bottom: height,
    };
    fill_box(pixels, width, whole, page, 1.0);

    // Top hairline (`palette.hover(HAIRLINE)`, 1 scaled px) marks the seam under the card; rows start
    // below it at `rows_top`.
    fill_box(
        pixels,
        width,
        RECT {
            left: 0,
            top: 0,
            right: width,
            bottom: (scale.round() as i32).max(1),
        },
        palette.hover(HAIRLINE),
        1.0,
    );

    let stripe = text_paint::scaled(STRIPE_PIXELS as i32, scale).max(0);
    let name_style = name_style();
    let facts_style = facts_style();

    // Facts-line inks mirror `src/text/audio_preview/page.rs::fact_runs`: `Format` -> `palette.number`,
    // `Reading` -> `palette.foreground`, `Note` -> `muted`; ` · ` separators -> `muted`
    // (`MUTED_INK` = `blend(background, foreground, 0.45)`).
    let muted = text_paint::blend(palette.background, palette.foreground, MUTED_INK);
    let separator = " · ";

    // GDI leaves the alpha byte 0 in every run it writes (`src/text/pin_chrome.rs` module doc), so
    // each drawn box is accumulated in `boxes` and sealed to alpha 255 at the end of this function.
    let mut boxes = Vec::new();
    let mut painter = text_paint::RunPainter::new(surface, scale);
    // Facts runs use `facts_scale(scale)` (12/13 of band scale, one px under body at 13 px); the clock
    // uses the full-scale `painter` (full body size).
    let small = facts_scale(scale);
    let mut small_painter = text_paint::RunPainter::new(surface, small);

    let first = band.first.min(band.shown.len());
    let last = (first + layout.visible.max(0) as usize).min(band.shown.len());
    let drawn = band.shown.get(first..last).unwrap_or(&[]);

    // `first`/`last` are positions in `shown`; each `index` below is a row index (`band.shown[pos]`),
    // and `showing`/`picked`/`named`/`scrolled` compare against that row index, never a position.
    let mut places: Vec<(usize, i32, i32)> = drawn
        .iter()
        .copied()
        .enumerate()
        .map(|(step, index)| {
            let top = layout.rows_top + step as i32 * layout.row_height;
            let bottom = (top + layout.row_height).min(layout.rows_bottom);
            (index, top, bottom)
        })
        .collect();

    // Leftover below `visible` whole rows: draw the next shown row into it, clipped at
    // `peek_floor = rows_bottom.min(height)` (`places` gets one extra entry). Normally zero (snapped
    // height); nonzero mid-drag or when clamped short. XREF: `snapped_playlist_height`, `paint_search`.
    let peek_floor = layout.rows_bottom.min(height);
    if let Some(index) = band.shown.get(last).copied() {
        let top = layout.rows_top + (last - first) as i32 * layout.row_height;
        let bottom = (top + layout.row_height).min(peek_floor);
        if bottom > top {
            places.push((index, top, bottom));
        }
    }

    boxes.reserve(places.len() * 6);

    for (index, top, bottom) in places {
        let Some(row) = band.rows.get(index) else {
            continue;
        };
        if bottom <= top {
            continue;
        }

        let picked = band.picked == Some(index);
        // Under-row wash: `picked` -> `wash` (`ROW_WASH`), else `named` -> `named_wash`
        // (`ROW_NAMED_WASH`, half the lift), else page. Picked wins when both match one row.
        let named = band.named == Some(index);
        let under = match (picked, named) {
            (true, _) => wash,
            (false, true) => named_wash,
            (false, false) => page,
        };
        let band_rect = RECT {
            left: 0,
            top,
            right: width,
            bottom,
        };
        if picked || named {
            fill_box(pixels, width, band_rect, under, 1.0);
        }

        if band.showing == Some(index) && stripe > 0 {
            fill_box(
                pixels,
                width,
                RECT {
                    left: 0,
                    top,
                    right: stripe,
                    bottom,
                },
                palette.accent,
                1.0,
            );
        }

        // GDI clips runs to their boxes (`ETO_CLIPPED`, `src/text/text_paint.rs::paint_run`). Clamp
        // both line boxes to the row's clamped `bottom` (full rows: own bottom; peek row: `rows_bottom`;
        // zero height when the row has no room) so lines keep their vertical place in the visible part.
        let (mut name_box, mut facts_box) = line_boxes(&layout, top, scale);
        name_box.bottom = name_box.bottom.min(bottom).max(name_box.top);
        facts_box.bottom = facts_box.bottom.min(bottom).max(facts_box.top);

        // Scrolled row (`band.scrolled` entry for this row index): draw the whole name at
        // `name_box.left - offset`; otherwise fit once with an ellipsis (`fit_title`). Four travelling
        // rows: hovered, picked, showing, menu-named
        // (`src/ui/preview_window/pin_playlist.rs::set_the_marquee`).
        let scrolled = band
            .scrolled
            .iter()
            .find(|(row, _)| *row == index)
            .map(|(_, offset)| *offset);
        let shown_name = match scrolled {
            Some(_) => row.name.clone(),
            None => fit_title(
                surface,
                &name_style,
                &row.name,
                name_box.right - name_box.left,
                scale,
            ),
        };
        let origin = name_box.left - scrolled.unwrap_or(0);

        painter.draw(
            &shown_name,
            origin,
            name_box,
            &name_style,
            palette.foreground,
            under,
        );
        boxes.push(name_box);

        // Facts line: parts in their own inks separated by muted ` · `; stops when the next separator
        // or fact would pass `facts_box.right`; the last fact is fitted/cut into the remaining room.
        let mut x = facts_box.left;
        for (at, fact) in row.facts.iter().enumerate() {
            let ink = match fact.kind {
                audio_preview::FactKind::Format => palette.number,
                audio_preview::FactKind::Reading => palette.foreground,
                audio_preview::FactKind::Note => muted,
            };

            if at > 0 {
                let width = measure(surface, &facts_style, separator, small);
                if x + width > facts_box.right {
                    break;
                }
                small_painter.draw(
                    separator,
                    x,
                    RECT {
                        left: x,
                        right: x + width,
                        ..facts_box
                    },
                    &facts_style,
                    muted,
                    under,
                );
                boxes.push(RECT {
                    left: x,
                    right: x + width,
                    ..facts_box
                });
                x += width;
            }

            let room = facts_box.right - x;
            let text = fit_title(surface, &facts_style, &fact.text, room, small);
            let width = measure(surface, &facts_style, &text, small);
            if width == 0 {
                break;
            }
            let run = RECT {
                left: x,
                right: x + width,
                ..facts_box
            };
            small_painter.draw(&text, x, run, &facts_style, ink, under);
            boxes.push(run);
            x += width;

            if width >= room {
                break;
            }
        }
        boxes.push(facts_box);

        if let Some(clock) = row.clock.as_deref() {
            let measured = measure(surface, &facts_style, clock, scale);
            let clock_box = RECT {
                left: layout.clock_left,
                top: facts_box.top,
                right: layout.clock_right,
                bottom: facts_box.bottom,
            };
            if clock_box.right > clock_box.left {
                // Clock ink = `palette.accent`, same accent as the card's clock/bar
                // (`src/text/audio_preview/page.rs::paint`).
                painter.draw(
                    clock,
                    clock_origin(clock_box.right, clock_box.left, measured),
                    clock_box,
                    &facts_style,
                    palette.accent,
                    under,
                );
                boxes.push(clock_box);
            }
        }

        // Two painters share one DC surface; each caches its selected font, so both must forget after
        // a row or the next run is drawn in the other's face (`RunPainter::forget_the_face`).
        painter.forget_the_face();
        small_painter.forget_the_face();
    }

    // No-match note: drawn at first-row height in muted facts style within `[text_left, facts_right)`;
    // caller supplies it only when `shown` is empty (`NO_MATCHES`).
    if let Some(note) = band.note {
        let run = RECT {
            left: layout.text_left,
            top: layout.rows_top
                + ((layout.row_height - text_paint::scaled(FACTS_PIXELS as i32, small)).max(0) / 2),
            right: layout.facts_right,
            bottom: layout.rows_bottom,
        };
        small_painter.draw(note, layout.text_left, run, &facts_style, muted, page);
        small_painter.forget_the_face();
        boxes.push(run);
    }

    // Scrollbar after rows: track `blend(page, foreground, TRACK_INK)` over `layout.track`
    // (`rows_top..rows_bottom`), then thumb `blend(page, foreground, THUMB_INK)` via `playlist_thumb`.
    if let Some((left, right)) = layout.track {
        let track = RECT {
            left,
            top: layout.rows_top,
            right,
            bottom: layout.rows_bottom,
        };
        fill_box(
            pixels,
            width,
            track,
            text_paint::blend(page, palette.foreground, TRACK_INK),
            1.0,
        );

        // `band.first` is the scroll position, `band.total` the number of positions.
        let (thumb_top, thumb_bottom) = playlist_thumb(&layout, band.first, band.total);
        fill_box(
            pixels,
            width,
            RECT {
                left,
                top: thumb_top,
                right,
                bottom: thumb_bottom,
            },
            text_paint::blend(page, palette.foreground, THUMB_INK),
            1.0,
        );
    }

    // Search pill last so it paints over the last rows; its GDI boxes are appended to `boxes`.
    if let Some(search) = band.search.as_ref() {
        boxes.extend(paint_search(
            surface, palette, &layout, search, scale, muted,
        ));
    }

    // Seal: GDI left alpha 0 in every `boxes` rect; set alpha 255 (clipped to surface) so the band is
    // fully opaque (layered-window hit test by pixel alpha).
    for box_ in &boxes {
        for y in box_.top.max(0)..box_.bottom.min(height) {
            for x in box_.left.max(0)..box_.right.min(width) {
                pixels[(y as usize * width as usize + x as usize) * 4 + 3] = 255;
            }
        }
    }
}

/// Paint the search pill (plate, outline, magnifier mark, clear ×, query or placeholder, selection
/// wash, caret) and return the rects GDI wrote so `paint_playlist` can seal their alpha.
///
/// INVARIANT: every GDI-written rect must be returned; an unsealed run is alpha 0 (a click-through
/// hole in the opaque band).
fn paint_search(
    surface: &DibSurface,
    palette: &ChromePalette,
    layout: &PlaylistLayout,
    search: &PlaylistSearch,
    scale: f32,
    muted: [u8; 3],
) -> Vec<RECT> {
    let width = surface.width as i32;
    let height = surface.height as i32;
    if width <= 0 || height <= 0 {
        return Vec::new();
    }

    let pixels = unsafe {
        std::slice::from_raw_parts_mut(
            surface.bits(),
            surface.width as usize * surface.height as usize * 4,
        )
    };

    let page = palette.background;
    // Slide: draw the pill whole at `painted_field_top` (shifted down by `(1 - slide) * pill height`),
    // then repaint `strip.bottom..field.bottom` with page at the end so the part below the band's
    // bottom pad is cut off. XREF: `src/ui/preview_window/pin_playlist.rs::slide_the_search_by`.
    let field_top = painted_field_top(layout, search.slide);
    let field = RECT {
        left: layout.search_left,
        top: field_top,
        right: layout.search_right,
        bottom: field_top + (layout.search_bottom - layout.search_top),
    };
    if field.right <= field.left || field.bottom <= field.top {
        return Vec::new();
    }
    // `strip`: full-width band span of the pill `search_top..search_bottom` clamped to `height`. Rows
    // above it are untouched by the pill; below `strip.bottom` is band pad, repainted page at the end.
    let strip = RECT {
        left: 0,
        top: layout.search_top,
        right: width,
        bottom: (layout.search_top + (layout.search_bottom - layout.search_top)).min(height),
    };

    // Pill geometry: radius = height / 2 (full capsule), outline `edge` = scaled(1 logical px) min 1,
    // plate = `blend(page, foreground, SEARCH_INK)`.
    let radius = (field.bottom - field.top) as f32 / 2.0;
    let edge = text_paint::scaled(SEARCH_EDGE_PIXELS as i32, scale).max(1);
    let plate = text_paint::blend(page, palette.foreground, SEARCH_INK);
    // ORDER: fill plate over the whole `field` rect, then stroke the outline inside the same rect
    // (`stroke_round_rect` insets by `edge`). The query run is inset by `edge` top/bottom so GDI's
    // opaque box fill never repaints the border.
    fill_round_rect(pixels, width, field, radius, plate, plate, 1.0);
    stroke_round_rect(
        pixels,
        width,
        field,
        radius,
        edge as f32,
        palette.hover(SEARCH_EDGE_INK),
        1.0,
    );

    // Search mark: hand-drawn magnifier (ring + 45-degree handle, `paint_search_mark`) centred
    // vertically on the pill, in `muted` ink, sized `scaled(SEARCH_MARK_PIXELS)`.
    let centre_y = (field.top + field.bottom) as f32 / 2.0;
    paint_search_mark(
        pixels,
        width,
        layout.search_mark,
        centre_y,
        text_paint::scaled(SEARCH_MARK_PIXELS as i32, scale),
        muted,
    );

    // Clear ×: drawn unconditionally (empty or not) in `muted`, centred in
    // `[search_close_left, search_close_right)`, span = that width, stroke `SEARCH_CLOSE_STROKE *
    // scale` (min 1). Hit zone is `search_close_holds` (extends to `search_right`).
    draw_cross(
        pixels,
        width,
        (layout.search_close_left + layout.search_close_right) / 2,
        centre_y as i32,
        layout.search_close_right - layout.search_close_left,
        (SEARCH_CLOSE_STROKE * scale).max(1.0),
        muted,
    );

    let text_left = search_text_left(layout);
    // Query/placeholder/caret all use `small = facts_scale(scale)` and facts style, so face, run box
    // and caret share one font size (`cell` = scaled body px at `small`, min 1).
    let small = facts_scale(scale);
    let level = facts_style().level as usize;
    let cell = text_paint::scaled(text_paint::LEVEL_FONT_PIXELS[level], small).max(1);
    // Run box is one line of `cell` px centred in the pill and inset by `edge` from `field.top` /
    // `field.bottom` (`top = centre_y - cell / 2`, clamped). GDI fills its box with the run background
    // (`ETO_OPAQUE`), so keeping `run` off the outline rows prevents repainting the pill border;
    // horizontal span is `text_left..search_text_right`.
    let top = centre_y as i32 - cell / 2;
    let run = RECT {
        left: text_left,
        top: top.max(field.top + edge),
        right: layout.search_text_right.max(text_left),
        bottom: (top + cell).min(field.bottom - edge),
    };

    let mut painter = text_paint::RunPainter::new(surface, small);
    let style = facts_style();
    // Pre-fill the run box with the pill plate: GDI's run background must be the pill surface, not the
    // band page.
    let under = RECT {
        left: run.left,
        right: run.right,
        ..run
    };
    fill_box(pixels, width, under, plate, 1.0);

    // Rects GDI writes for query/placeholder pieces; returned and sealed by `paint_playlist`.
    let mut boxes = Vec::new();

    if search.text.is_empty() {
        painter.draw(
            &crate::lang::tr!("pin.playlist.search"),
            text_left,
            run,
            &style,
            muted,
            plate,
        );
        // Placeholder drawn as one run; its whole box is returned for sealing.
        boxes.push(run);
    } else {
        let cut = fit_title(surface, &style, search.text, run.right - run.left, small);
        // Selection wash = `blend(plate, foreground, SEARCH_SELECTION_WASH)` (0.25, same fraction as
        // `src/text/pin_chrome/find_bar.rs::FIND_BAR_SELECTION_WASH`). Only drawn while
        // `search.focused` (`let_the_field_go` also drops the selection); `selection` byte offsets are
        // converted to char indices in `cut` via `find_bar::char_index` and clamped to `characters`.
        // XREF: `src/ui/preview_window/text_find_field.rs::Field::selection`.
        let characters = cut.chars().count();
        let selected = search
            .selection
            .filter(|_| search.focused)
            .map(|(from, to)| {
                (
                    super::find_bar::char_index(search.text, from).min(characters),
                    super::find_bar::char_index(search.text, to).min(characters),
                )
            })
            .filter(|(from, to)| from != to);

        // Prefix columns of `cut` measured once at `small`; shared by the wash rect and every piece so
        // both use identical boundaries.
        let columns = measure_run(surface, &style, &cut, small);
        let wash = text_paint::blend(plate, palette.foreground, SEARCH_SELECTION_WASH);
        if let Some((from, to)) = selected {
            let washed = RECT {
                left: text_left + columns.get(from).copied().unwrap_or(0),
                top: run.top,
                right: text_left + columns.get(to).copied().unwrap_or(0),
                bottom: run.bottom,
            };
            if washed.right > washed.left {
                fill_box(pixels, width, washed, wash, 1.0);
            }
        }

        // Split the run at selection edges (`edges` = {0, characters, from, to}, sorted/dedup); each
        // piece is drawn at its own column with wash (selected) or plate background, so glyph pieces and
        // wash never disagree on boundaries.
        let pieces: Vec<char> = cut.chars().collect();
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
            let left = text_left + columns[from];
            let piece = RECT {
                left,
                right: text_left + columns[to],
                ..run
            };
            if piece.right <= piece.left {
                continue;
            }
            let background = match selected {
                Some((start, end)) if start <= from && to <= end => wash,
                _ => plate,
            };
            painter.draw(&text, left, piece, &style, palette.foreground, background);
            boxes.push(piece);
        }
    }
    painter.forget_the_face();

    // Caret: drawn only when `focused && caret_lit`; x = `text_left` + width of query prefix up to
    // `caret` (clamped to `run.left..run.right - bar`), width `scaled(CARET_PIXELS)` min 1, coverage
    // 0.9 in `palette.accent`. Blink clock: `src/ui/preview_window/pin_playlist.rs::advance_the_search`
    // via `src/ui/preview_window/text_find_field.rs::CaretBlink`.
    if search.focused && search.caret_lit {
        let caret = search.caret.min(search.text.len());
        let carried = measure(surface, &style, &search.text[..caret], small);
        let bar = text_paint::scaled(CARET_PIXELS as i32, scale).max(1);
        let at = (text_left + carried).clamp(run.left, (run.right - bar).max(run.left));
        // Caret height = `cell` (font pixel size at `small`), not the line box height; centred on pill
        // `centre_y` so it matches the glyphs it sits between.
        let top = centre_y as i32 - cell / 2;

        // Accent ink: same as the row clock (`paint_playlist`) and the find bar caret
        // (`src/text/pin_chrome/find_bar.rs::paint_find_bar`); height `cell`.
        fill_box(
            pixels,
            width,
            RECT {
                left: at,
                top,
                right: at + bar,
                bottom: top + cell,
            },
            palette.accent,
            0.9,
        );
    }

    // Clip the pill's slide-out tail: repaint `strip.bottom..field.bottom.min(height)`
    // (`strip.bottom` == `search_bottom` == `rows_bottom`) with band page. Nothing else paints the
    // bottom pad.
    let below = RECT {
        top: strip.bottom,
        bottom: (field.bottom).min(height),
        ..strip
    };
    if below.bottom > below.top {
        fill_box(pixels, width, below, page, 1.0);
    }

    boxes
}

/// Hand-drawn magnifier for the search pill: ring + 45-degree handle in one `ink`, no font glyph.
///
/// `side` is the mark square in physical px (`scaled(SEARCH_MARK_PIXELS)`); ring radius =
/// `0.30 * side`, centre shifted `-0.06 * side` in y from `centre_y`, stroke =
/// `(GLYPH_STROKE_PIXELS * side / SEARCH_MARK_PIXELS).max(1)` (1.4 px at 1x). Returns without drawing
/// when `side <= 0`.
fn paint_search_mark(
    pixels: &mut [u8],
    width: i32,
    left: i32,
    centre_y: f32,
    side: i32,
    ink: [u8; 3],
) {
    if side <= 0 {
        return;
    }

    let stroke = (GLYPH_STROKE_PIXELS * side as f32 / SEARCH_MARK_PIXELS).max(1.0);
    // Geometry in the `side` square: ring centre at `left + radius + stroke / 2`, `centre_y - 0.06 *
    // side`; handle runs from the ring's lower-right 45-degree point to
    // `(centre_x + radius + stroke / 2, centre_y + radius + stroke / 2)`.
    let radius = side as f32 * 0.30;
    let centre_x = left as f32 + radius + stroke / 2.0;
    let centre_y = centre_y - side as f32 * 0.06;
    fill_ring(pixels, width, centre_x, centre_y, radius, stroke, ink, 1.0);
    stroke_segment(
        pixels,
        width,
        (
            centre_x + radius * std::f32::consts::FRAC_1_SQRT_2,
            centre_y + radius * std::f32::consts::FRAC_1_SQRT_2,
        ),
        (
            centre_x + radius + stroke / 2.0,
            centre_y + radius + stroke / 2.0,
        ),
        stroke,
        ink,
        1.0,
    );
}

/// Width of `text` in `style` at `scale` on `surface`, via
/// `src/text/pin_chrome/primitives.rs::measure_text`; 0 if font creation fails (callers treat 0 as
/// "nothing to draw" / stop).
fn measure(surface: &DibSurface, style: &text_paint::TextStyle, text: &str, scale: f32) -> i32 {
    super::primitives::measure_text(surface, style, text, scale)
}

/// Right-aligned origin for a clock of `measured` px in column `left..right`: `(right - measured).max(left)`
/// (short clocks sit at furthest right; the widest clock starts at `left`).
pub(crate) fn clock_origin(right: i32, left: i32, measured: i32) -> i32 {
    (right - measured).max(left)
}

/// Measured width of `CLOCK_REFERENCE` (`"0:00:00"`) in `facts_style()` at band scale, via
/// `GdiTextMeasurer`; `None` when measurement returns 0 (no scratch DC/font).
fn widest_clock(scale: f32) -> Option<i32> {
    let width = super::primitives::TextMeasurer::measure_width(
        &super::primitives::GdiTextMeasurer,
        &facts_style(),
        CLOCK_REFERENCE,
        super::primitives::DpiScale::from_factor(scale),
    );
    (width > 0).then_some(width)
}

/// Row name style: `NAME_LEVEL` (3, the card's `HEADER_LEVEL`) on `row_face()` (`crate::lang::ui_face`),
/// same face as the caption; not bold (unlike the card's bold header).
fn name_style() -> text_paint::TextStyle {
    styled(NAME_LEVEL)
}

/// Row facts/clock style: `BODY_LEVEL` on `row_face()`. Facts runs are drawn at `facts_scale(scale)`
/// (1 logical px under body); the clock is drawn by the full-scale painter (full body size).
pub(crate) fn facts_style() -> text_paint::TextStyle {
    styled(FACTS_LEVEL)
}

/// Scale for facts runs: `scale * (FACTS_PIXELS / LEVEL_FONT_PIXELS[FACTS_LEVEL])` = `scale * 12/13`.
///
/// `RunPainter`/`fit_title` create fonts at `scaled(LEVEL_FONT_PIXELS[level], scale)`, so passing this
/// scale to a `BODY_LEVEL` style yields `round(12 * scale)` px while keeping the style's level (body
/// table entry is 13 px; `FACTS_PIXELS` = 12).
fn facts_scale(scale: f32) -> f32 {
    let body = text_paint::LEVEL_FONT_PIXELS[FACTS_LEVEL as usize] as f32;

    scale * (FACTS_PIXELS / body)
}

/// Bare `TextStyle` at `level` on `row_face()`; foreground is passed per draw (`palette.foreground`,
/// `muted`, `palette.number`/`accent`).
fn styled(level: u8) -> text_paint::TextStyle {
    text_paint::TextStyle {
        foreground: [0, 0, 0],
        background: None,
        bold: false,
        italic: false,
        underline: false,
        strike: false,
        level,
        face: row_face(),
    }
}

/// Build one band row for `path`: `file_stem` name, facts (`src/text/audio_preview/card.rs::facts_of`
/// when `src/readers/audio_track.rs::probed` returns `Probed::Track`, else extension uppercase
/// `Format` + `size_label` `Note`), and clock (`Track::duration` -> `card::clock`).
///
/// Costs one cached probe lookup + one stat (`size_label`) per row: called from
/// `src/ui/preview_window/pin_playlist.rs::PinPlaylist::hold_the_walk` when the order moves or a probe
/// reading lands, never from paint.
pub(crate) fn playlist_row(path: &Path) -> PlaylistRow {
    let track = match audio_track::probed(path) {
        Probed::Track(track) => Some(track),
        _ => None,
    };

    let facts = match track.as_ref() {
        Some(track) => audio_preview::facts_of(track, path),
        // Unprobed: extension (Format) + size (Note) only; size is the one fact needing no probe.
        None => vec![
            audio_preview::Fact {
                text: audio_preview::extension_of(path).to_uppercase(),
                kind: audio_preview::FactKind::Format,
            },
            audio_preview::Fact {
                text: audio_preview::size_label(path),
                kind: audio_preview::FactKind::Note,
            },
        ],
    };

    PlaylistRow {
        name: path
            .file_stem()
            .map(|stem| stem.to_string_lossy().to_string())
            .unwrap_or_default(),
        facts,
        clock: track
            .as_ref()
            .and_then(|track| track.duration)
            .map(audio_preview::clock),
    }
}

/// Row height in logical px: 44 (two text lines + padding; scaled by `playlist_row_height`).
const ROW_PIXELS: f32 = 44.0;

/// Search pill height in logical px: 24 (`scaled(SEARCH_PIXELS)`), fixed regardless of band height
/// (the band only repositions the pill via `search_field_top`; short bands clamp pill height).
const SEARCH_PIXELS: f32 = 24.0;

/// Caret bar width in logical px (1.5, scaled min 1); drawn in `palette.accent` at 0.9 coverage.
const CARET_PIXELS: f32 = 1.5;

/// Clear-× span and stroke in logical px: span 5.0, stroke 1.6.
///
/// Span is 3 px under the magnifier's ~8 px inked span (`SEARCH_MARK_PIXELS` 11 square), keeping the ×
/// visually subordinate. Stroke 1.6 matches `src/text/pin_chrome/find_bar.rs::FIND_BAR_MARK_STROKE`
/// (not the caption's 1.4 `GLYPH_STROKE_PIXELS`).
const SEARCH_CLOSE_PIXELS: f32 = 5.0;
const SEARCH_CLOSE_STROKE: f32 = 1.6;

/// Search mark square `SEARCH_MARK_PIXELS` (11), pill left pad `SEARCH_PAD_PIXELS` (10) and gap
/// between mark and query `SEARCH_MARK_GAP_PIXELS` (6), in logical px.
const SEARCH_MARK_PIXELS: f32 = 11.0;
const SEARCH_PAD_PIXELS: f32 = 10.0;
const SEARCH_MARK_GAP_PIXELS: f32 = 6.0;

/// Pill plate lift over band page: `blend(page, foreground, 0.07)` (blend fraction).
const SEARCH_INK: f32 = 0.07;

/// Pill outline lift over band page: `palette.hover(0.22)` — slightly stronger than the 0.18 hairline
/// lift used by caption/card (`HAIRLINE`).
const SEARCH_EDGE_INK: f32 = 0.22;

/// Pill outline width in logical px (1.0, scaled min 1); the query run is inset by this from
/// `field.top`/`field.bottom` so GDI's opaque box never repaints the outline (`paint_search`).
const SEARCH_EDGE_PIXELS: f32 = 1.0;

/// Band pad in logical px (10): rows_top/rows_bottom inset and pill left/right inset. Wider than
/// `EDGE_PIXELS` (6) on purpose so no row is drawn under either resize edge strip.
const PAD_PIXELS: f32 = 10.0;

/// Reach around the search strip in logical px (16): pointer within `-REACH..width + REACH` in x and
/// `field_top - REACH..height + REACH` in y counts as reaching for the pill (`playlist_reach`).
const REACH_PIXELS: f32 = 16.0;

/// Accent stripe width in logical px (3) at a row's left edge, drawn only on the `showing` row.
const STRIPE_PIXELS: f32 = 3.0;

/// Scrollbar track width and row gap in logical px: `SCROLLBAR_PIXELS` (4) and `SCROLLBAR_GAP_PIXELS`
/// (6, also the stripe-to-text gap and part of the scrolling right margin).
///
/// Hit zone is much wider than the painted 4 px bar: `clock_right - 1..width` (`playlist_track_holds`).
const SCROLLBAR_PIXELS: f32 = 4.0;
const SCROLLBAR_GAP_PIXELS: f32 = 6.0;
/// Scrollbar track margin from the window's right edge (logical px 2); track occupies
/// `[width - margin - bar, width - margin)`.
const TRACK_MARGIN_PIXELS: f32 = 2.0;

/// Clock column width and facts gap in logical px: `CLOCK_PIXELS` (56, room for `1:02:03` at body
/// size), `CLOCK_GAP_PIXELS` (8) between the facts line and the clock column.
const CLOCK_PIXELS: f32 = 56.0;
const CLOCK_GAP_PIXELS: f32 = 8.0;

/// Widest clock shape `"0:00:00"`: measured to cut the row name column against the widest drawn clock
/// (`widest_clock` in `playlist_layout`), so no clock length overruns the name.
const CLOCK_REFERENCE: &str = "0:00:00";

/// Gap in logical px (5) between the name column's right edge (`name_right`) and the drawn widest
/// clock's left edge (`clock_origin`), so name ink stops short of clock ink.
const NAME_GAP_PIXELS: f32 = 5.0;

/// Playlist row face: `crate::lang::ui_face()`, same as the caption's face
/// (`src/text/pin_chrome/primitives.rs::caption_face`); language-localized UI face.
fn row_face() -> &'static str {
    crate::lang::ui_face()
}

/// Row name level = 3 (matches `src/text/audio_preview/card.rs::HEADER_LEVEL`); `FACTS_LEVEL` =
/// `BODY_LEVEL` (0 = 13 px body entry in `text_paint::LEVEL_FONT_PIXELS`).
const NAME_LEVEL: u8 = 3;
const FACTS_LEVEL: u8 = text_paint::BODY_LEVEL;

/// Facts line font size in logical px: body table entry (13) minus 1 = 12; `facts_scale` turns it
/// into a scale for `BODY_LEVEL` styles.
const FACTS_PIXELS: f32 = text_paint::LEVEL_FONT_PIXELS[FACTS_LEVEL as usize] as f32 - 1.0;

/// Picked-row wash lift over page: `palette.hover(0.10)` (same as caption button hover).
const ROW_WASH: f32 = 0.10;

/// Menu-named-row wash lift: `palette.hover(0.05)` = half `ROW_WASH`, distinct from picked
/// (`PlaylistBand::named`); picked wins when both match.
const ROW_NAMED_WASH: f32 = 0.05;

/// Muted ink for facts `Note` runs and ` · ` separators: `blend(background, foreground, 0.45)` = 45%
/// foreground mixed into page. GOTCHA: the card mutes with `blend(foreground, page, 0.45)` = 55%
/// foreground (`src/text/audio_preview/page.rs::build_page`), so the two muted inks are not equal.
const MUTED_INK: f32 = 0.45;

/// Selection wash lift over the pill plate: `blend(plate, foreground, 0.25)`; same 0.25 fraction as
/// `src/text/pin_chrome/find_bar.rs::FIND_BAR_SELECTION_WASH` (same wash, different base).
const SEARCH_SELECTION_WASH: f32 = 0.25;

/// Band chrome ink fractions: top hairline `palette.hover(0.18)` (same as caption hairline
/// `src/text/pin_chrome/caption.rs::paint_caption`), scrollbar track `blend(page, foreground, 0.10)`,
/// thumb `blend(page, foreground, 0.45)`.
const HAIRLINE: f32 = 0.18;
const TRACK_INK: f32 = 0.10;
const THUMB_INK: f32 = 0.45;

/// Rows a wheel notch steps: 3 whole rows. One notch = `WHEEL_DELTA` (120) units, so
/// `rows = notches * WHEEL_ROWS / WHEEL_DELTA` in `src/ui/preview_window/pin_playlist.rs::step_the_notches`.
pub(crate) const WHEEL_ROWS: i32 = 3;

/// Resize edge strip height in logical px (6) at the window's top and bottom rows: a press within this
/// strip of the window edge drags band height instead of picking a row (`playlist_edge_at`).
pub(crate) const EDGE_PIXELS: f32 = 6.0;
