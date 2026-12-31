//! Card page model and paint: the text runs on a sound's card, the bar's row and hit band, the
//! boxes of the controls a pinned card carries, and the GDI paint that fills them.
//!
//! Nothing on the page is kept: `src/text/audio_preview/card.rs::measure` and
//! `src/text/audio_preview/card.rs::render` both call `build_page` and drop the `Page`, so layout,
//! hit-testing (`src/text/audio_preview/card.rs::bar_share_at`,
//! `src/text/audio_preview/card.rs::control_at`, `src/text/audio_preview/card.rs::facts_rect`) and
//! `paint` all read one set of arithmetic — a bar drawn under the name is the line a press is
//! answered against. Only the `Track` facts behind the card are cached
//! (`src/readers/audio_track.rs`); `render` returns a BGRA frame like every other painted preview
//! (`src/text/text_paint.rs`).

use super::card::{
    clock, AudioPreviewOptions, Card, CardChrome, CardControl, Fact, FactKind, BAR_GAP_PIXELS,
    BAR_PIXELS, BAR_REACH_PIXELS, CHASE_DIVISOR, CHASE_SECONDS, CONTROL_GAP_PIXELS,
    CONTROL_SIDE_PIXELS, HEADER_LEVEL, MARK_CELL_ADVANCES, MIN_CONTENT_ADVANCES, RULE_GAP_PIXELS,
    RULE_PIXELS, TIME_GAP_ADVANCES, TRACK_PIXELS, WINDOW_BUTTON_CUSHION_PIXELS,
    WINDOW_BUTTON_GAP_PIXELS, WINDOW_BUTTON_REVEAL_PIXELS,
};
use crate::text::pin_chrome::{
    self, fill_disc, fill_ring, stroke_segment, surface_pixels, ControlGlyph,
};
use crate::text::text_paint::{
    blend, fill_rect, plain_style, readable, rgb, scaled, DibSurface, RunPainter, TextMetrics,
    TextStyle, BODY_LEVEL,
};
use crate::text::text_theme::LoadedTheme;
use windows::Win32::Foundation::RECT;
use windows::Win32::Graphics::Gdi::{CreateCompatibleDC, DeleteDC};

// ----------------------------------------------------------------------- page

/// One run of the card: text drawn from `origin` into the clip box `x..x + width`, in `style`.
pub(super) struct PageRun {
    pub(super) text: String,
    /// Left edge of the clip box the run is drawn in (`x..x + width`); callers that place runs
    /// side by side (e.g. `clock_runs`) advance this by each run's width.
    pub(super) x: i32,
    pub(super) width: i32,
    /// X the text itself starts at. Equal to `x` for clock runs and unclipped facts runs; differs
    /// for the scrolled header name (`Card::name_offset`) and for a facts run scrolled past the
    /// clip box's left edge (`Card::facts_offset`, both in `src/text/audio_preview/card.rs`). The
    /// clip box (`x..x + width`) stays fixed while `origin` moves.
    pub(super) origin: i32,
    pub(super) style: TextStyle,
}

/// The bar's geometry in card coordinates plus the played-part span (`fill_start`/`fill_width`,
/// relative to the bar's own left edge; see `fill_span`).
#[derive(Debug)]
pub(super) struct Bar {
    pub(super) left: i32,
    pub(super) width: i32,
    pub(super) top: i32,
    pub(super) height: i32,
    pub(super) track_height: i32,
    /// Played-part start/width in bar-local pixels. With `Card::duration` unset or <= 0 the bar
    /// shows a moving chase block instead (`fill_span`); `Card::elapsed == None` gives (0, 0).
    pub(super) fill_start: i32,
    pub(super) fill_width: i32,
}

/// Ripple count in a beat's train (see `mark`, `paint`).
const RIPPLE_COUNT: usize = 3;
/// Facts-line separators: between two facts, and between the played clock and its total.
/// GOTCHA: `src/text/pin_chrome/playlist.rs` duplicates the ` · ` separator and a 0.45 muted
/// blend for its own facts line, but the two muted inks are not equal: page
/// `blend(foreground, page_color, 0.45)` = 55 % foreground vs playlist
/// `blend(background, foreground, 0.45)` = 45 % foreground
/// (`src/text/pin_chrome/playlist.rs::MUTED_INK`).
const FACT_SEPARATOR: &str = " · ";
const CLOCK_SEPARATOR: &str = " / ";

/// Ripple fade at full travel: ring coverage is `1.0 - RIPPLE_FADE * share`, where `share =
/// (radius - dot_radius) / (reach - dot_radius)` (see `paint`). At `reach` a ripple is drawn at
/// 0.4 coverage (two fifths of the full accent); near the dot it is full.
const RIPPLE_FADE: f32 = 0.6;

/// Dot radius as a share of `Mark::reach` (a fifth); the dot is the fixed centre the ripples
/// travel out from (see `mark`).
const MARK_DOT_SHARE: f32 = 0.2;

/// The mark beside the name: dot centre/radius plus the beat's ripple train, in card pixels
/// (`f32`; `fill_disc`/`fill_ring` sample pixel centres at `+0.5`).
///
/// The dot is drawn, not a bullet glyph, and its size and centre never change with `Card::beat`
/// (see `mark`).
#[derive(Clone, Copy)]
pub(super) struct Mark {
    /// Dot centre x in card pixels (from the card's left edge).
    pub(super) center_x: f32,
    /// Dot centre y in card pixels (from the card's top edge).
    pub(super) center_y: f32,
    /// Dot radius in card pixels; unaffected by `Card::beat` (ripples move, the dot stands).
    pub(super) radius: f32,
    /// Front ripple's radius at `beat = 1` in card pixels (the mark's maximum ripple radius):
    /// `min(center_x, center_y, name_left - center_x) - thickness / 2 - 1`, floored at 0. `mark`
    /// derives the dot radius and ripple travel from it; `paint` uses `reach - radius` as the
    /// fade span.
    pub(super) reach: f32,
    /// Ripple radii in card pixels, smallest first (`[0]` trails, `[2]` is the front), and all
    /// `0.0` for a card at rest (`Card::beat == 0`). `paint` skips any radius <= `radius` (the
    /// beat has drawn that ripple back inside the dot).
    pub(super) ripples: [f32; RIPPLE_COUNT],
    /// Ripple stroke width in card pixels at full weight (`scaled(1, scale)`); `paint` draws it as
    /// `thickness * home`, `home = ((radius - dot_radius) / dot_radius).clamp(0, 1)`, so the stroke
    /// narrows to 0 as a ripple arrives at the dot.
    pub(super) thickness: f32,
}

/// The bar's row in card coordinates: top, height (`BAR_PIXELS` scaled, independent of controls)
/// and track height (`TRACK_PIXELS` scaled).
///
/// SHARED: drawing (`build_page`/`paint`) and hit-testing
/// (`src/text/audio_preview/card.rs::bar_share_at`, `src/text/audio_preview/card.rs::control_at`,
/// `control_boxes`) all derive from this one row; never compute it twice.
pub(super) struct BarRow {
    pub(super) top: i32,
    pub(super) height: i32,
    pub(super) track_height: i32,
}

/// The facts line's row in card coordinates: top (under the rule) and height (`metrics.line_height`
/// of `BODY_LEVEL`).
///
/// SHARED: drawn from here (`build_page`) and hit-tested as the scroll-engage band in
/// `src/text/audio_preview/card.rs::facts_rect`; same one-arithmetic rule as `BarRow`.
#[derive(Clone, Copy)]
pub(super) struct FactsRow {
    pub(super) top: i32,
    pub(super) height: i32,
}

/// Facts row: walks the page column from `header_line` down through the rule and its gap; height
/// is the body line's.
pub(super) fn facts_row(metrics: &TextMetrics) -> FactsRow {
    let (_, rule_top) = header_line(metrics);

    FactsRow {
        top: rule_top + scaled(RULE_PIXELS, metrics.scale) + scaled(RULE_GAP_PIXELS, metrics.scale),
        height: metrics.line_height[BODY_LEVEL as usize],
    }
}

/// Bar row: walks the same page column `build_page` does (top margin, header line, rule gap, rule,
/// rule gap, body line, bar gap); height is `BAR_PIXELS` scaled and track `TRACK_PIXELS` scaled.
///
/// INVARIANT: row height excludes the control buttons: `CONTROL_SIDE_PIXELS` is taller and the
/// buttons are centred on the row, overflowing into the gaps, so a pinned card is the same height
/// as a hover card (see `control_boxes`).
pub(super) fn bar_row(metrics: &TextMetrics) -> BarRow {
    BarRow {
        // Page-column walk: padding + header line + rule gap + rule + rule gap + body line + bar
        // gap (matches `header_line`/`facts_row`; keep the three in step).
        top: metrics.padding
            + metrics.line_height[HEADER_LEVEL as usize]
            + scaled(RULE_GAP_PIXELS, metrics.scale)
            + scaled(RULE_PIXELS, metrics.scale)
            + scaled(RULE_GAP_PIXELS, metrics.scale)
            + metrics.line_height[BODY_LEVEL as usize]
            + scaled(BAR_GAP_PIXELS, metrics.scale),
        height: scaled(BAR_PIXELS, metrics.scale),
        track_height: scaled(TRACK_PIXELS, metrics.scale),
    }
}

/// Band around the bar that a press is answered against, in card coordinates: the bar row plus
/// `BAR_GAP_PIXELS` above and `BAR_REACH_PIXELS` below, clamped to the card's bottom edge
/// (`row.top + row.height + padding`) so it never reaches the margin that carries the window.
///
/// SHARED: one band for both `src/text/audio_preview/card.rs::bar_share_at` and
/// `src/text/audio_preview/card.rs::control_at` (Seek), so the bar's ends and middle answer the
/// same question. `contains` is half-open on right/bottom.
pub(super) struct BarBand {
    pub(super) left: i32,
    pub(super) right: i32,
    pub(super) top: i32,
    pub(super) bottom: i32,
}

impl BarBand {
    pub(super) fn contains(&self, x: i32, y: i32) -> bool {
        x >= self.left && x < self.right && y >= self.top && y < self.bottom
    }
}

pub(super) fn bar_band(row: BarRow, left: i32, right: i32, metrics: &TextMetrics) -> BarBand {
    // Card bottom edge = row bottom + page bottom padding; the clamp keeps the reach inside the
    // card.
    let card_bottom = row.top + row.height + metrics.padding;

    BarBand {
        left,
        right,
        top: row.top - scaled(BAR_GAP_PIXELS, metrics.scale),
        bottom: (row.top + row.height + scaled(BAR_REACH_PIXELS, metrics.scale)).min(card_bottom),
    }
}

/// Control boxes of a pinned card, in card coordinates: the three transport buttons at the content
/// box's left, the bar filling what is left of the row, the volume button at its right edge, and
/// the four window buttons in the top-right corner.
///
/// SINGLE SOURCE: `build_page`/`paint` draw from these and
/// `src/text/audio_preview/card.rs::control_at`, `src/text/audio_preview/card.rs::control_box`,
/// `src/text/audio_preview/card.rs::control_hit_boxes` and `src/text/audio_preview/card.rs::bar_share_at`
/// hit-test against them — a box laid out by one arithmetic and hit-tested by another would answer
/// a press in the wrong place. `Copy` so one `control_boxes` call serves both the bar's edges and
/// the whole row.
#[derive(Clone, Copy)]
pub(super) struct CardBoxes {
    pub(super) previous: RECT,
    pub(super) play: RECT,
    pub(super) next: RECT,
    pub(super) volume: RECT,
    pub(super) bar: RECT,
    pub(super) always_on_top: WindowButtonBox,
    pub(super) detach: WindowButtonBox,
    pub(super) minimize: WindowButtonBox,
    pub(super) close: WindowButtonBox,
}

/// One of the four top-right window buttons with its two boxes in card coordinates: `drawn` is
/// the glyph box, `hit` is the press box.
///
/// The two differ because the button (`window_button_side`) is twice what the top margin alone
/// holds: the drawn box stands in the name line's rows, and `hit` widens it up to the window's top
/// edge (`y = 0`) and down to `window_button_reach` (drawn bottom + cushion; see
/// [`window_button_boxes`]).
#[derive(Clone, Copy)]
pub(super) struct WindowButtonBox {
    /// Glyph box in card coordinates; `paint` also clears it to the page colour before drawing.
    pub(super) drawn: RECT,
    /// Press box: x = `drawn.left..drawn.right`, y = `0..window_button_reach(metrics)`.
    pub(super) hit: RECT,
}

impl CardBoxes {
    /// Box `control` uses for hit-testing (`src/text/audio_preview/card.rs::control_at`,
    /// `src/text/audio_preview/card.rs::control_box`): row controls return their drawn box (drawn
    /// == hit); `Seek` returns the bar's row box (`self.bar`), NOT the wider `bar_band` hit band;
    /// the four window buttons return `hit` (the glyph itself is drawn in `drawn`, see
    /// [`WindowButtonBox`]).
    pub(super) fn rect(&self, control: CardControl) -> Option<RECT> {
        Some(match control {
            CardControl::Previous => self.previous,
            CardControl::Play => self.play,
            CardControl::Next => self.next,
            CardControl::Seek => self.bar,
            CardControl::Volume => self.volume,
            CardControl::AlwaysOnTop => self.always_on_top.hit,
            CardControl::Detach => self.detach.hit,
            CardControl::Minimize => self.minimize.hit,
            CardControl::Close => self.close.hit,
        })
    }

    /// Which top-right window button contains `(x, y)` in card coordinates, if any: tests the four
    /// `hit` boxes (not `drawn`), in the order AlwaysOnTop, Detach, Minimize, Close.
    pub(super) fn window_button_at(&self, x: i32, y: i32) -> Option<CardControl> {
        if holds(self.always_on_top.hit, x, y) {
            return Some(CardControl::AlwaysOnTop);
        }
        if holds(self.detach.hit, x, y) {
            return Some(CardControl::Detach);
        }
        if holds(self.minimize.hit, x, y) {
            return Some(CardControl::Minimize);
        }
        if holds(self.close.hit, x, y) {
            return Some(CardControl::Close);
        }
        None
    }
}

/// Lay out the control boxes for a card `width` px wide at `metrics`' scale; `None` when
/// `controls` is false (the hover card; callers asking about a pinned card's boxes pass true).
///
/// CONTRACT: row buttons are `CONTROL_SIDE_PIXELS` squares, gap `CONTROL_GAP_PIXELS`, centred on
/// `bar_row`; the bar is the content width left between `next` and `volume` (may be zero width);
/// the four window buttons come from `window_button_boxes`.
pub(super) fn control_boxes(
    metrics: &TextMetrics,
    width: u32,
    controls: bool,
) -> Option<CardBoxes> {
    if !controls {
        return None;
    }

    let side = scaled(CONTROL_SIDE_PIXELS, metrics.scale);
    let gap = scaled(CONTROL_GAP_PIXELS, metrics.scale);
    let row = bar_row(metrics);

    // Buttons are centred on the bar row: they overhang it into the gap above and the bottom
    // margin, so the card keeps hover-card height. Drawn box == hit box for these controls.
    let centre = row.top + row.height / 2;
    let top = centre - side / 2;
    let button = |left: i32| RECT {
        left,
        top,
        right: left + side,
        bottom: top + side,
    };

    let left = metrics.padding;
    let right = width as i32 - metrics.padding;

    let previous = button(left);
    let play = button(previous.right + gap);
    let next = button(play.right + gap);
    let volume = button(right - side);
    let bar_left = next.right + gap;
    let (always_on_top, detach, minimize, close) = window_button_boxes(metrics, width as i32);

    Some(CardBoxes {
        previous,
        play,
        next,
        volume,
        // Bar box: the bar's own row height (`BAR_PIXELS` scaled), not the buttons'
        // `CONTROL_SIDE_PIXELS` square, spanning `next.right + gap .. volume.left - gap`, clamped
        // to zero width when the card is too narrow. Seek's hit band is `bar_band`, wider than
        // this box; `src/text/audio_preview/card.rs::bar_share_at` returns None when across <= 0.
        bar: RECT {
            left: bar_left,
            top: row.top,
            right: (volume.left - gap).max(bar_left),
            bottom: row.top + row.height,
        },
        always_on_top,
        detach,
        minimize,
        close,
    })
}

/// `(header_top, rule_top)` in card coordinates. `rule_top = padding + header line height +
/// RULE_GAP_PIXELS`; `header_top` centres the header's ink band (inclusive rows `ink_top..=
/// ink_bottom` of `TextMetrics`) in `0..rule_top`, so header ink is equidistant from the card's
/// top border and the rule without changing card height.
///
/// Called by `build_page` and by `facts_row` (which the hit-test helpers in
/// `src/text/audio_preview/card.rs` use without building a page).
fn header_line(metrics: &TextMetrics) -> (i32, i32) {
    let header_height = metrics.line_height[HEADER_LEVEL as usize];
    let rule_gap = scaled(RULE_GAP_PIXELS, metrics.scale);

    let rule_top = metrics.padding + header_height + rule_gap;
    let header_top = (rule_top
        - metrics.ink_top[HEADER_LEVEL as usize]
        - metrics.ink_bottom[HEADER_LEVEL as usize]
        - 1)
        / 2;

    (header_top, rule_top)
}

/// Side in card pixels of a window button: `2 * max(padding - 2 * gap, 0)`, where `padding` is
/// the card's top margin (`TextMetrics::padding`) and `gap = scaled(WINDOW_BUTTON_GAP_PIXELS)`.
/// Twice what fits inside the top margin, so buttons overhang into the name line's rows (see
/// [`window_button_boxes`]).
fn window_button_side(metrics: &TextMetrics) -> i32 {
    let gap = scaled(WINDOW_BUTTON_GAP_PIXELS, metrics.scale);
    (metrics.padding - gap * 2).max(0) * 2
}

/// Bottom y (card coordinates) of a window button's press box: `side + gap +
/// scaled(WINDOW_BUTTON_CUSHION_PIXELS)` — drawn box bottom (`gap + side`, since the drawn box
/// starts at y = `gap`) + cushion. Also the height of `window_button_band` (see
/// [`window_button_boxes`]).
fn window_button_reach(metrics: &TextMetrics) -> i32 {
    let gap = scaled(WINDOW_BUTTON_GAP_PIXELS, metrics.scale);
    window_button_side(metrics) + gap + scaled(WINDOW_BUTTON_CUSHION_PIXELS, metrics.scale)
}

/// Vertical half of the "hand is near the window buttons" test, in window/card y coordinates:
/// returns the press-box bottom `window_button_reach(metrics)` at `dpi`/`options` font scale,
/// or 0 when `window_button_layout` fails (DC/metrics unavailable).
///
/// CONTRACT: caller must require `y < band` AND `window_button_span(..).0 <= x < .1`; either
/// axis alone accepts too much of the card (see
/// `src/ui/preview_window/pin_lifecycle.rs::pin_audio_window_buttons_at`). Returned 0 makes every
/// non-negative y fail `y < band`, i.e. disables the window buttons on that machine/path.
pub(crate) fn window_button_band(dpi: u32, options: AudioPreviewOptions) -> i32 {
    window_button_layout(dpi, options, window_button_reach).unwrap_or(0)
}

/// Horizontal half of the window-button test on a card of `width` px: `(always_on_top.drawn.left
/// - margin, close.drawn.right + margin)` in card x, `margin = scaled(WINDOW_BUTTON_REVEAL_PIXELS)`.
/// The buttons sit against the right border, so the leftmost/rightmost drawn boxes are the span
/// ends. Returns `(0, 0)` when `window_button_layout` fails. Must be ANDed with
/// `window_button_band` (see there).
pub(crate) fn window_button_span(dpi: u32, options: AudioPreviewOptions, width: i32) -> (i32, i32) {
    window_button_layout(dpi, options, |metrics| {
        let (always_on_top, _, _, close) = window_button_boxes(metrics, width);
        let margin = scaled(WINDOW_BUTTON_REVEAL_PIXELS, metrics.scale);
        (
            always_on_top.drawn.left - margin,
            close.drawn.right + margin,
        )
    })
    .unwrap_or((0, 0))
}

/// Run `f` on fresh `TextMetrics` from a throwaway memory DC (`CreateCompatibleDC(None)` +
/// `DeleteDC`), for window-button helpers that have no card page/metrics in hand
/// (`window_button_band`/`window_button_span`). Returns `None` if the DC or metrics fail.
fn window_button_layout<R>(
    dpi: u32,
    options: AudioPreviewOptions,
    f: impl FnOnce(&TextMetrics) -> R,
) -> Option<R> {
    let dc = unsafe { CreateCompatibleDC(None) };
    if dc.0.is_null() {
        return None;
    }

    let answer = TextMetrics::new(dc, dpi, options.font_scale_percent).map(|metrics| f(&metrics));

    unsafe {
        let _ = DeleteDC(dc);
    }

    answer
}

/// The four top-right window buttons of a pinned card, in card coordinates, returned in the order
/// AlwaysOnTop, Detach, Minimize, Close. `AlwaysOnTop` toggles keep-on-top; `Detach` hands the
/// window to its own process (`src/ui/preview_window/pin_detach.rs`); `Minimize` shrinks the pin
/// into its bubble; `Close` ends pin, player and window together (all acted on in
/// `src/ui/preview_window/pin_input.rs::pinned_audio_control_release`).
///
/// Layout: squares of `window_button_side(metrics)` against the right border, with `gap =
/// scaled(WINDOW_BUTTON_GAP_PIXELS)` from the card's right edge, from the top edge, and between
/// each pair; from right to left: close, minimize, detach, always_on_top. Every left/right is
/// `.max(0)`-clamped so a narrow card collapses the boxes at x = 0.
///
/// Each `hit` box = the `drawn` box widened upward to `y = 0` (window top edge) and downward to
/// `window_button_reach` (drawn bottom + cushion). Buttons are twice the top margin's fit, so they
/// stand in the name line's rows: the name scrolls underneath with its box and scroll unchanged
/// (`paint` clears `drawn` to page colour before drawing the mark), and a hit box stopping at the
/// name line's top would be smaller than the button it answers for. `WINDOW_BUTTON_CUSHION_PIXELS`
/// is a logical-pixel measure scaled by `metrics.scale` (3 logical px = the 2px gap + 1px of the
/// name line's leading, see its doc in `src/text/audio_preview/card.rs`).
pub(super) fn window_button_boxes(
    metrics: &TextMetrics,
    width: i32,
) -> (
    WindowButtonBox,
    WindowButtonBox,
    WindowButtonBox,
    WindowButtonBox,
) {
    let gap = scaled(WINDOW_BUTTON_GAP_PIXELS, metrics.scale);
    let side = window_button_side(metrics);

    // Right to left: close, minimize, detach, always_on_top; same gap and side, clamped at x = 0.
    let close = RECT {
        left: (width - gap - side).max(0),
        top: gap,
        right: (width - gap).max(0),
        bottom: gap + side,
    };
    let minimize = RECT {
        left: (close.left - gap - side).max(0),
        top: gap,
        right: (close.left - gap).max(0),
        bottom: gap + side,
    };
    let detach = RECT {
        left: (minimize.left - gap - side).max(0),
        top: gap,
        right: (minimize.left - gap).max(0),
        bottom: gap + side,
    };
    let always_on_top = RECT {
        left: (detach.left - gap - side).max(0),
        top: gap,
        right: (detach.left - gap).max(0),
        bottom: gap + side,
    };

    // Press-box bottom = window_button_reach: side + gap (drawn bottom) + cushion
    // (`WINDOW_BUTTON_CUSHION_PIXELS` scaled, 3 logical px = the 2px gap + 1px of the name line's
    // leading). It reaches into the name's rows, where the buttons stand; a hit box stopping at
    // the name line's top would answer for less than the button.
    let bottom = window_button_reach(metrics);

    (
        WindowButtonBox {
            drawn: always_on_top,
            hit: RECT {
                left: always_on_top.left,
                top: 0,
                right: always_on_top.right,
                bottom,
            },
        },
        WindowButtonBox {
            drawn: detach,
            hit: RECT {
                left: detach.left,
                top: 0,
                right: detach.right,
                bottom,
            },
        },
        WindowButtonBox {
            drawn: minimize,
            hit: RECT {
                left: minimize.left,
                top: 0,
                right: minimize.right,
                bottom,
            },
        },
        WindowButtonBox {
            drawn: close,
            hit: RECT {
                left: close.left,
                top: 0,
                right: close.right,
                bottom,
            },
        },
    )
}

/// Whether `(x, y)` is inside `rect` in card coordinates; half-open on right/bottom, so two
/// touching boxes never both claim the same pixel row/column.
pub(super) fn holds(rect: RECT, x: i32, y: i32) -> bool {
    x >= rect.left && x < rect.right && y >= rect.top && y < rect.bottom
}

/// One laid-out card: what to draw (runs, mark, control boxes) and how big it came out (pixels,
/// padding).
pub(super) struct Page {
    pub(super) header: Vec<PageRun>,
    pub(super) header_top: i32,
    pub(super) header_height: i32,
    pub(super) rule_top: i32,
    pub(super) rule_height: i32,
    pub(super) facts: Vec<PageRun>,
    pub(super) facts_top: i32,
    pub(super) facts_height: i32,
    pub(super) bar: Bar,
    /// Beat mark: dot plus ripple radii for `Card::beat`. `None` only for `empty_page`; at rest
    /// (`beat == 0`) the ripples are all 0.0 and `paint` draws the dot alone.
    pub(super) mark: Option<Mark>,
    /// Control boxes for a pinned card (`card.controls.is_some()`); `None` for a hover card.
    pub(super) boxes: Option<CardBoxes>,
    /// Control state (wash + glyphs), mirrors `card.controls`; kept out of `CardBoxes` because
    /// hit-testing rebuilds the boxes without any of this
    /// (`src/text/audio_preview/card.rs::control_at`).
    pub(super) chrome: Option<CardChrome>,
    pub(super) width: u32,
    pub(super) height: u32,
    pub(super) padding: i32,
}

/// Build the mark for `beat` (clamped to `0.0..=1.0`) in card pixels.
///
/// Dot centre: x = `padding + header_advance / 2` (half a header advance from the card's left
/// margin); y = `header_top + (ink_top + ink_bottom + 1) / 2 + offset_y` (vertical middle of the
/// header ink band plus the configured offset). `reach = min(center_x, center_y, name_left -
/// center_x) - thickness / 2 - 1`, floored at 0: the farthest the front ripple can stand without
/// touching the card's left/top edge or the name box (half a stroke + 1 px air). `radius = reach *
/// MARK_DOT_SHARE`.
///
/// Ripple train (only while `beat > 0`; otherwise all radii stay 0.0): `travel = max(reach -
/// radius, 0)`, `front = travel * beat`, `gap = travel / RIPPLE_COUNT`; ripple `i` (ascending) =
/// `radius + front - gap * (RIPPLE_COUNT - 1 - i)`. The front ripple's radius is `radius +
/// travel * beat`; the others follow at fixed spacing and drop inside the dot (then skipped by
/// `paint`) as the beat falls (see `Card::beat`).
fn mark(beat: f32, metrics: &TextMetrics, header_top: i32, name_left: i32, offset_y: f32) -> Mark {
    let beat = beat.clamp(0.0, 1.0);

    let advance = metrics.advance[HEADER_LEVEL as usize].max(1) as f32;
    let ink_top = metrics.ink_top[HEADER_LEVEL as usize] as f32;
    let ink_bottom = metrics.ink_bottom[HEADER_LEVEL as usize] as f32;
    let center_x = metrics.padding as f32 + advance / 2.0;
    let center_y = header_top as f32 + (ink_top + ink_bottom + 1.0) / 2.0 + offset_y;
    let thickness = scaled(1, metrics.scale) as f32;
    let reach =
        (center_x.min(center_y).min(name_left as f32 - center_x) - thickness / 2.0 - 1.0).max(0.0);
    let radius = reach * MARK_DOT_SHARE;

    // Ripple train: the front leads across `travel`; others follow at `travel / RIPPLE_COUNT`
    // spacing. At low beat the trailing ripples sit inside the dot and `paint` skips them.
    let mut ripples = [0.0; RIPPLE_COUNT];
    if beat > 0.0 {
        let travel = (reach - radius).max(0.0);
        let front = travel * beat;
        let gap = travel / RIPPLE_COUNT as f32;
        for (index, ripple) in ripples.iter_mut().enumerate() {
            *ripple = radius + front - gap * (RIPPLE_COUNT - 1 - index) as f32;
        }
    }

    Mark {
        center_x,
        center_y,
        radius,
        reach,
        ripples,
        thickness,
    }
}

/// Build the card's `Page` for a `box_width` x `box_height` box at `metrics` scale.
///
/// CONTRACT: `width = max(box_width, 2 * padding + body_advance * MIN_CONTENT_ADVANCES)`; facts
/// width and name width never widen the card (facts are clipped/scrolled per `facts_edge` and
/// `fact_runs`, the name is drawn whole and scrolled per `Card::name_offset`).
/// `height = bar_row.top + bar_row.height + padding` (content-driven; `box_height` is used only
/// by the guard below). If `box_height < padding * 2 + header_height`, returns `empty_page` (same
/// width, height 1, no content).
pub(super) fn build_page(
    card: &Card,
    theme: &LoadedTheme,
    metrics: &TextMetrics,
    box_width: u32,
    box_height: u32,
    mark_offset_y: f32,
) -> Page {
    let header_advance = metrics.advance[HEADER_LEVEL as usize].max(1);
    let body_advance = metrics.advance[BODY_LEVEL as usize].max(1);
    let header_height = metrics.line_height[HEADER_LEVEL as usize];
    let padding = metrics.padding;

    let rule_height = scaled(RULE_PIXELS, metrics.scale);
    let bar_row = bar_row(metrics);
    let facts_row = facts_row(metrics);

    let page_color = rgb(theme.background());
    let foreground = rgb(theme.foreground());
    let muted = blend(foreground, page_color, 0.45);
    let number = readable(
        rgb(theme.style_for_scopes(&["constant.numeric"]).foreground),
        page_color,
    );
    let accent = readable(
        rgb(theme.style_for_scopes(&["support.function"]).foreground),
        page_color,
    );

    // Width: fill `box_width`, floored at `padding * 2 + body_advance * MIN_CONTENT_ADVANCES`.
    // Neither facts width nor name width feeds this: facts give way/scroll (`facts_edge`,
    // `fact_runs`), and a long name is drawn whole and scrolled under its box (`Card::name_offset`).
    let mark_cell = header_advance * MARK_CELL_ADVANCES;
    let content = ((box_width as i32) - padding * 2).max(body_advance * MIN_CONTENT_ADVANCES);
    let width = (content + padding * 2).max(1) as u32;

    // Guard: a box shorter than top padding + header line + bottom padding cannot hold a card;
    // `empty_page` keeps the floored width and returns height 1 with no runs/boxes/mark.
    if (box_height as i32) < padding * 2 + header_height {
        return empty_page(width, padding);
    }

    let content_left = padding;
    let content_right = width as i32 - padding;

    // Header name run: clip box `name_left..content_right`, text origin shifted left by
    // `card.name_offset.max(0)` so a name too long is drawn whole and scrolled under a fixed
    // clip box (same origin != x pattern as clipped facts runs in `push_fact_run`).
    // INVARIANT: this run's style (HEADER_LEVEL, bold) must match `name_style()`:
    // `src/text/audio_preview/card.rs::NameScroll::of` measures the name with `name_style()`, and
    // this run is what gets clipped.
    let name_left = content_left + mark_cell;
    let header = vec![PageRun {
        text: card.name.clone(),
        x: name_left,
        width: content_right - name_left,
        origin: name_left - card.name_offset.max(0),
        style: {
            let mut style = plain_style(HEADER_LEVEL);
            style.foreground = foreground;
            style.bold = true;
            style
        },
    }];

    let (header_top, rule_top) = header_line(metrics);
    let facts_top = facts_row.top;

    let bar_width = content_right - content_left;
    // Facts box right edge = `facts_right` (content_right - measured clock width - `advance *
    // TIME_GAP_ADVANCES`, or content_right with no clock), drawn back to the last whole fact that
    // fits (`facts_edge`). At rest (`facts_offset == 0`) only whole facts inside the box draw; a
    // line wider than the box scrolls when `card.facts_offset > 0`
    // (`src/text/audio_preview/card.rs::facts_scroll`).
    let mut facts = fact_runs(
        &card.facts,
        content_left,
        facts_edge(
            &card.facts,
            content_left,
            facts_right(card, content_right, body_advance, metrics.scale),
            body_advance,
            metrics.scale,
        ),
        card.facts_offset,
        body_advance,
        metrics.scale,
        muted,
        foreground,
        number,
    );
    facts.extend(clock_runs(
        card,
        content_right,
        body_advance,
        metrics.scale,
        muted,
        accent,
    ));

    let boxes = control_boxes(metrics, width, card.controls.is_some());
    let bar_left = boxes.map_or(content_left, |boxes| boxes.bar.left);
    let bar_span = boxes.map_or(bar_width, |boxes| boxes.bar.right - boxes.bar.left);
    let (fill_start, fill_width) = fill_span(card, bar_span, metrics.scale);

    Page {
        header,
        header_top,
        header_height,
        rule_top,
        rule_height,
        facts,
        facts_top,
        facts_height: facts_row.height,
        bar: Bar {
            left: bar_left,
            width: bar_span,
            top: bar_row.top,
            height: bar_row.height,
            track_height: bar_row.track_height,
            fill_start,
            fill_width,
        },
        boxes,
        chrome: card.controls,
        mark: Some(mark(
            card.beat,
            metrics,
            header_top,
            name_left,
            mark_offset_y,
        )),
        width,
        // Content-driven height: bar row bottom + bottom padding; `box_height` is only the guard
        // above, not a height source (see `audio_box_room` in `src/ui/preview_window/dimensions.rs`).
        height: ((bar_row.top + bar_row.height + padding) as u32).max(1),
        padding,
    }
}

/// Empty `Page` for a box shorter than `padding * 2 + header_height`: keeps `width`, height 1,
/// no runs/boxes/chrome/mark.
fn empty_page(width: u32, padding: i32) -> Page {
    Page {
        header: Vec::new(),
        header_top: 0,
        header_height: 0,
        rule_top: 0,
        rule_height: 0,
        facts: Vec::new(),
        facts_top: 0,
        facts_height: 0,
        bar: Bar {
            left: 0,
            width: 0,
            top: 0,
            height: 0,
            track_height: 0,
            fill_start: 0,
            fill_width: 0,
        },
        boxes: None,
        chrome: None,
        mark: None,
        width,
        height: 1,
        padding,
    }
}

/// Played-part span `(start, width)` in bar-local pixels. `Card::elapsed == None` -> `(0, 0)`.
/// With known positive `duration`: `(0, round(bar_width * elapsed / duration).clamp(0,
/// bar_width))`. With `duration` unset or <= 0 (a stream): a chase block `block = (bar_width /
/// CHASE_DIVISOR).max(scaled(6, scale)).min(bar_width)` whose lead moves 0..=`bar_width - block`
/// with `phase = (elapsed % CHASE_SECONDS) / CHASE_SECONDS`, width `block.min(bar_width - lead)`.
pub(super) fn fill_span(card: &Card, bar_width: i32, scale: f32) -> (i32, i32) {
    let Some(elapsed) = card.elapsed else {
        return (0, 0);
    };

    match card.duration {
        Some(duration) if duration > 0.0 => {
            let filled =
                ((bar_width as f64 * elapsed / duration).round() as i32).clamp(0, bar_width);
            (0, filled)
        }
        // Unknown/zero duration with elapsed known: a chase block crosses the track left to right
        // and restarts each cycle. Lead stays within `bar_width - block`, so the block never
        // shrinks to 0 and the bar never reads as stopped.
        _ => {
            let block = (bar_width / CHASE_DIVISOR)
                .max(scaled(6, scale))
                .min(bar_width);
            let phase = (elapsed % CHASE_SECONDS) / CHASE_SECONDS;
            let travel = (bar_width - block).max(0);
            let lead = (phase * f64::from(travel)) as i32;
            (lead, block.min(bar_width - lead).max(0))
        }
    }
}

/// Clock readout runs at the facts line's right edge, right-aligned from `clock_parts(card)`
/// (played, separator, total). Only index 0 (the played number) is drawn in `accent`, and only
/// when `card.elapsed` is `Some`; the separator, the total, and a duration-only readout (no
/// player) are `muted`. Every run has `origin == x`.
#[allow(clippy::too_many_arguments)] // The card, the edge it ends at, the font and the two inks.
pub(super) fn clock_runs(
    card: &Card,
    right: i32,
    advance: i32,
    scale: f32,
    muted: [u8; 3],
    accent: [u8; 3],
) -> Vec<PageRun> {
    let style = body_style();
    let parts = clock_parts(card);
    let total: i32 = parts
        .iter()
        .map(|text| text_width(&style, text, advance, scale))
        .sum();
    let mut x = right - total;
    // Accent marks the played number only: index 0 when `card.elapsed.is_some()` (see `clock_parts`).
    let played = card.elapsed.is_some();

    parts
        .into_iter()
        .enumerate()
        .map(|(index, text)| {
            let width = text_width(&style, &text, advance, scale);
            let run = PageRun {
                text,
                x,
                width,
                origin: x,
                style: {
                    let mut style = plain_style(BODY_LEVEL);
                    style.foreground = if index == 0 && played { accent } else { muted };
                    style
                },
            };
            x += width;
            run
        })
        .collect()
}

/// Clock readout parts, joined by `CLOCK_SEPARATOR`: `[elapsed, " / ", duration]` when both are
/// known and `duration > 0`; `[elapsed]` when only elapsed; `[duration]` when only `duration >
/// 0`; empty otherwise. Used for drawing (`clock_runs`) and measuring (`clock_width` ->
/// `facts_right`).
fn clock_parts(card: &Card) -> Vec<String> {
    match (card.elapsed, card.duration) {
        (Some(elapsed), Some(duration)) if duration > 0.0 => {
            vec![clock(elapsed), CLOCK_SEPARATOR.to_string(), clock(duration)]
        }
        (Some(elapsed), _) => vec![clock(elapsed)],
        (None, Some(duration)) if duration > 0.0 => vec![clock(duration)],
        _ => Vec::new(),
    }
}

/// Width in pixels of `clock_parts(card)` at body style; the room `facts_right` subtracts.
fn clock_width(card: &Card, advance: i32, scale: f32) -> i32 {
    let style = body_style();
    clock_parts(card)
        .iter()
        .map(|text| text_width(&style, text, advance, scale))
        .sum()
}

/// Right edge x available to the facts line: `content_right` when the readout has no parts
/// (`clock_width == 0`), else `content_right - clock_width(card, advance, scale) - advance *
/// TIME_GAP_ADVANCES`. Measured from the actual readout (`clock_width`), not reserved for the
/// longest possible clock, so short cards keep their facts-line width.
pub(super) fn facts_right(card: &Card, content_right: i32, advance: i32, scale: f32) -> i32 {
    let clock = clock_width(card, advance, scale);

    if clock == 0 {
        content_right
    } else {
        content_right - clock - advance * TIME_GAP_ADVANCES
    }
}

/// Facts with non-empty `text`, in order, for measuring (`facts_width`/`facts_edge`) and laying
/// (`fact_runs`). An empty fact (`channel_label(0)` -> "" for 0 channels, see
/// `src/text/audio_preview/card.rs::channel_label`) is skipped whole so no separator stands between
/// nothing and nothing.
fn laid_facts(facts: &[Fact]) -> impl Iterator<Item = &Fact> {
    facts.iter().filter(|fact| !fact.text.is_empty())
}

/// Full laid width of the facts line in pixels including separators between laid facts (none
/// before the first); the `want` from which a scroll's travel is computed in
/// `src/text/audio_preview/card.rs::facts_scroll` (see `Card::facts_offset`).
pub(super) fn facts_width(facts: &[Fact], advance: i32, scale: f32) -> i32 {
    let style = body_style();
    let mut width = 0;

    for (index, fact) in laid_facts(facts).enumerate() {
        if index > 0 {
            width += text_width(&style, FACT_SEPARATOR, advance, scale);
        }
        width += text_width(&style, &fact.text, advance, scale);
    }

    width
}

/// Right edge x of the facts box at rest (offset 0): returns `right` when the whole line fits or
/// when no fact fits (the first is cut at `right`), else the end x of the last whole fact that
/// fits together with its preceding separator. One number per card: scrolling clips inside this
/// fixed box (`fact_runs`/`push_fact_run`), it does not move the edge.
pub(super) fn facts_edge(facts: &[Fact], left: i32, right: i32, advance: i32, scale: f32) -> i32 {
    let style = body_style();
    let mut edge = left;

    for (index, fact) in laid_facts(facts).enumerate() {
        let mark = if index == 0 {
            0
        } else {
            text_width(&style, FACT_SEPARATOR, advance, scale)
        };
        let next = edge + mark + text_width(&style, &fact.text, advance, scale);
        if next > right {
            break;
        }
        edge = next;
    }

    if edge == left || edge - left == facts_width(facts, advance, scale) {
        right
    } else {
        edge
    }
}

/// Lay the facts as runs inside `left..right` (see `facts_edge`), with a separator run before
/// every laid fact after the first. `offset` shifts the whole line left (`x = left -
/// offset.max(0)`); each piece is clipped to `left..right` by `push_fact_run` and skipped if it
/// does not overlap the box. `right` is the facts box's edge at rest, so a line too wide for the
/// room is clipped/scrolls rather than cutting a whole fact that fits.
///
/// Ink by `FactKind`: `Format` -> `number`, `Reading` -> `foreground`, `Note` -> `muted`;
/// separators use `muted`. A separator is emitted only together with the fact after it, so the
/// visible line never ends on an orphan separator.
// Nine: the line, its box, the scroll offset, font metrics and the three fact inks — the page
// reads them all in one place and passes them to this one layout walk.
#[allow(clippy::too_many_arguments)]
fn fact_runs(
    facts: &[Fact],
    left: i32,
    right: i32,
    offset: i32,
    advance: i32,
    scale: f32,
    muted: [u8; 3],
    foreground: [u8; 3],
    number: [u8; 3],
) -> Vec<PageRun> {
    let style = body_style();
    let mut runs = Vec::new();
    let mut x = left - offset.max(0);
    let mut first = true;

    for fact in laid_facts(facts) {
        let mark = if first {
            0
        } else {
            text_width(&style, FACT_SEPARATOR, advance, scale)
        };
        let start = x + mark;
        let width = text_width(&style, &fact.text, advance, scale);
        let laid = (start + width).min(right) > start.max(left);

        if laid {
            if !first {
                push_fact_run(
                    &mut runs,
                    FACT_SEPARATOR,
                    x,
                    left,
                    right,
                    advance,
                    scale,
                    muted,
                );
            }

            let ink = match fact.kind {
                FactKind::Format => number,
                FactKind::Reading => foreground,
                FactKind::Note => muted,
            };
            push_fact_run(
                &mut runs, &fact.text, start, left, right, advance, scale, ink,
            );
        }

        x = start + width;
        first = false;
    }

    runs
}

/// Push the visible part of one facts piece `text` starting at unclipped x `x` (pixel width
/// `text_width`), clipped to `left..right` so nothing is ever drawn over the clock. The run's `x`
/// is the clipped box left, `width` the clipped width, `origin` the unclipped text x. Returns the
/// unclipped x where the next piece starts; skips the run when no pixel of it lies in the box.
///
/// It clips rather than cuts, so a line the room cannot hold scrolls across the card while the
/// part past the edge stays out of sight (see `Card::facts_offset`).
#[allow(clippy::too_many_arguments)] // The piece, its place, the box, the font and its ink.
fn push_fact_run(
    runs: &mut Vec<PageRun>,
    text: &str,
    x: i32,
    left: i32,
    right: i32,
    advance: i32,
    scale: f32,
    ink: [u8; 3],
) -> i32 {
    let style = body_style();
    let width = text_width(&style, text, advance, scale);
    let box_left = x.max(left);
    let box_right = (x + width).min(right);

    if box_right > box_left {
        runs.push(PageRun {
            text: text.to_string(),
            x: box_left,
            width: box_right - box_left,
            origin: x,
            style: {
                let mut style = plain_style(BODY_LEVEL);
                style.foreground = ink;
                style
            },
        });
    }

    x + width
}

// -------------------------------------------------------------------- drawing

/// Paint `page` into `surface` (BGRA premultiplied, `surface.width * surface.height * 4` bytes).
///
/// ORDER: fill whole surface with theme background; draw header and facts runs via
/// `RunPainter::draw` (each run's rect is filled with page colour and text clipped to it by
/// `ETO_OPAQUE | ETO_CLIPPED`, see `src/text/text_paint.rs::paint_run`); draw the beat mark disc
/// and ripples over the runs (they share the mark's centre, so a beat travels around the dot);
/// draw the rule; draw the bar track then its played part; finally, when both `page.boxes` and
/// `page.chrome` are `Some`, draw row-button washes, row glyphs (`pin_chrome::paint_card_control`)
/// and window buttons (clear each `drawn` box to page colour, then `paint_window_button`).
///
/// `boxes` and `chrome` are both `Some` only for a pinned card (`build_page` sets both from
/// `card.controls`); `chrome == None` skips the rest of `paint` (the controls block is last).
pub(super) fn paint(surface: &DibSurface, page: &Page, theme: &LoadedTheme, scale: f32) {
    let page_color = rgb(theme.background());
    let foreground = rgb(theme.foreground());
    let rule_color = blend(page_color, foreground, 0.18);
    let number = readable(
        rgb(theme.style_for_scopes(&["constant.numeric"]).foreground),
        page_color,
    );
    let accent = readable(
        rgb(theme.style_for_scopes(&["support.function"]).foreground),
        page_color,
    );

    fill_rect(
        surface,
        RECT {
            left: 0,
            top: 0,
            right: surface.width as i32,
            bottom: surface.height as i32,
        },
        page_color,
    );

    let mut painter = RunPainter::new(surface, scale);
    for (runs, top, height) in [
        (&page.header, page.header_top, page.header_height),
        (&page.facts, page.facts_top, page.facts_height),
    ] {
        for run in runs {
            painter.draw(
                &run.text,
                run.origin,
                RECT {
                    left: run.x,
                    top,
                    right: run.x + run.width,
                    bottom: top + height,
                },
                &run.style,
                run.style.foreground,
                page_color,
            );
        }
    }

    if let Some(mark) = page.mark {
        // SAFETY: `surface_pixels` returns the surface's own bits, valid for
        // `width * height * 4` bytes; no GDI call runs while this CPU-fill slice is live, and the
        // slice ends with this block (contract of
        // `src/text/pin_chrome/primitives.rs::surface_pixels`).
        let buffer = unsafe {
            std::slice::from_raw_parts_mut(
                surface_pixels(surface),
                surface.width as usize * surface.height as usize * 4,
            )
        };
        fill_disc(
            buffer,
            surface.width as i32,
            mark.center_x,
            mark.center_y,
            mark.radius,
            accent,
            1.0,
        );
        for radius in mark.ripples {
            // Skip ripples drawn back inside the dot (and every ripple radius at rest, which is
            // 0.0): what is left of a weak beat is its front ripple.
            if radius <= mark.radius {
                continue;
            }
            // Stroke width narrows linearly from full weight at `out >= dot_radius` to 0 at the dot
            // edge (`home = out / dot_radius`). Ring coverage fades with `share = out / (reach -
            // dot_radius)` to `1 - RIPPLE_FADE` at max reach, so the mark shrinks without a size
            // jump when a fall ends (see `Mark::thickness`, `RIPPLE_FADE`).
            let out = radius - mark.radius;
            let home = (out / mark.radius).clamp(0.0, 1.0);
            let share = (out / (mark.reach - mark.radius)).clamp(0.0, 1.0);
            fill_ring(
                buffer,
                surface.width as i32,
                mark.center_x,
                mark.center_y,
                radius,
                mark.thickness * home,
                accent,
                1.0 - RIPPLE_FADE * share,
            );
        }
    }

    if page.rule_height > 0 {
        fill_rect(
            surface,
            RECT {
                left: page.padding,
                top: page.rule_top,
                right: surface.width as i32 - page.padding,
                bottom: page.rule_top + page.rule_height,
            },
            rule_color,
        );
    }

    if page.bar.width > 0 && page.bar.height > 0 {
        // Track (`track_height`) is vertically centred in the bar row, so it sits on the buttons'
        // centre line rather than at the row top (see `BarRow`).
        let centre = page.bar.top + page.bar.height / 2;
        let track_top = centre - page.bar.track_height / 2;
        fill_rect(
            surface,
            RECT {
                left: page.bar.left,
                top: track_top,
                right: page.bar.left + page.bar.width,
                bottom: track_top + page.bar.track_height,
            },
            rule_color,
        );

        if page.bar.fill_width > 0 {
            // Played part is `scaled(BAR_PIXELS)` thick about the same centre: same line as the
            // track at a heavier weight, independent of controls standing in the row (see `BarRow`).
            let played = scaled(BAR_PIXELS, scale);
            let played_top = centre - played / 2;
            fill_rect(
                surface,
                RECT {
                    left: page.bar.left + page.bar.fill_start,
                    top: played_top,
                    right: page.bar.left + page.bar.fill_start + page.bar.fill_width,
                    bottom: played_top + played,
                },
                accent,
            );
        }
    }

    if let Some(boxes) = page.boxes.as_ref() {
        let Some(chrome) = page.chrome.as_ref() else {
            return;
        };

        // Row-button washes first (pressed 0.18 / hovered 0.10 blend of foreground into page
        // colour over each drawn box), then glyphs on top. A hover card carries no controls, so
        // only a pin shows a pointer here: the card is the pin's media band, hence the card itself
        // is where the pointer is visible (`PinnedPreview::audio_hovered` in
        // `src/ui/preview_window/pin_model.rs`).
        for control in [
            CardControl::Previous,
            CardControl::Play,
            CardControl::Next,
            CardControl::Volume,
        ] {
            let Some(rect) = boxes.rect(control) else {
                continue;
            };

            let wash = if chrome.pressed == Some(control) {
                Some(0.18)
            } else if chrome.hovered == Some(control) {
                Some(0.10)
            } else {
                None
            };
            if let Some(amount) = wash {
                fill_rect(surface, rect, blend(page_color, foreground, amount));
            }
        }

        for (control, glyph) in [
            (CardControl::Previous, ControlGlyph::Previous),
            (
                CardControl::Play,
                if chrome.playing {
                    ControlGlyph::Pause
                } else {
                    ControlGlyph::Play
                },
            ),
            (CardControl::Next, ControlGlyph::Next),
            (CardControl::Volume, ControlGlyph::Volume(chrome.volume)),
        ] {
            if let Some(rect) = boxes.rect(control) {
                pin_chrome::paint_card_control(surface, rect, glyph, foreground, scale);
            }
        }

        // Window buttons are painted last as marks only: no wash and no box outline in any state;
        // the ink is the only thing that changes. At rest a stateless button wears `foreground`
        // and `accent` when hovered/pressed (the played-bar accent). State-carrying buttons
        // (`AlwaysOnTop` -> `chrome.always_on_top`, `Detach` -> `chrome.detached`) wear `number`
        // (the facts-line numbers ink) at rest and `blend(number, white, 0.35)` when lit, so a
        // kept-on-top pin is not mistaken for a hovered stateless button (see
        // `CardChrome::detached`). Before each mark `button.drawn` is filled with page colour:
        // buttons stand in the name's rows and the name scrolls underneath; the clear keeps the
        // name from showing through the mark. Visibility (`chrome.window_buttons`) is decided by
        // the caller from `window_button_band` + `window_button_span` (see
        // `src/ui/preview_window/pin_lifecycle.rs::pin_audio_window_buttons_at`).
        if chrome.window_buttons {
            for (control, button) in [
                (CardControl::AlwaysOnTop, &boxes.always_on_top),
                (CardControl::Detach, &boxes.detach),
                (CardControl::Minimize, &boxes.minimize),
                (CardControl::Close, &boxes.close),
            ] {
                fill_rect(surface, button.drawn, page_color);

                let lit = chrome.hovered == Some(control) || chrome.pressed == Some(control);
                // Only AlwaysOnTop and Detach carry window state; Minimize/Close are stateless.
                let wearing_state = match control {
                    CardControl::AlwaysOnTop => chrome.always_on_top,
                    CardControl::Detach => chrome.detached,
                    _ => false,
                };
                let color = match (wearing_state, lit) {
                    (false, false) => foreground,
                    (false, true) => accent,
                    (true, false) => number,
                    // State ink lit toward white under the hand: brightest mark in the corner
                    // while the pointer is on it.
                    (true, true) => blend(number, [255, 255, 255], 0.35),
                };
                paint_window_button(surface, button.drawn, control, color, scale);
            }
        }
    }
}

/// Raw BGRA pixel slice of `surface` (`surface.width * surface.height * 4` bytes), reborrowed per
/// mark as the buffer `stroke_segment` writes into.
///
/// WHY per mark rather than one slice for the whole paint: a mark that mixes `fill_rect` (whole-
/// pixel boxes) with `stroke_segment` has no `&mut` slice live across `fill_rect` (see
/// `paint_window_button`).
///
/// SAFETY: same contract as `pin_chrome::surface_pixels`: `surface` must not be drawn into by GDI
/// while the slice lives, and no other slice/borrow of its pixels may be live at the same time.
/// The length is `surface.width * surface.height * 4` and the surface is a top-down 32-bit DIB.
#[allow(clippy::mut_from_ref)] // The pixels are the surface's own, behind the pointer `surface_pixels` hands back.
fn card_pixels(surface: &DibSurface) -> &mut [u8] {
    unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    }
}

/// Draw one top-right window button mark into `rect` (card coordinates) in `ink`: AlwaysOnTop =
/// ceiling + stem + up arrow (pin), Detach = two overlapping window outlines, Minimize = dash,
/// Close = two crossing strokes. Any other `control` is a no-op: row buttons are drawn by
/// `pin_chrome::paint_card_control` (`src/text/pin_chrome/transport.rs`), the bar by `paint`.
///
/// WHY hand-drawn instead of the caption's glyph machinery: caption glyph spans (`GLYPH_PIXELS` =
/// 10 logical px, floored at 6 in `src/text/pin_chrome/caption.rs::paint_glyph`;
/// `src/text/pin_chrome/transport.rs::size_in` clamps to >= 6) exceed this button's quarter-side
/// inset box (`window_button_side` = 16 logical px at 100%, inset box = side / 2 = 8), so a
/// caption mark would overflow `rect`.
///
/// Each mark is `scaled(1, scale)` px thick (1 logical px), inset by a quarter of `rect`'s side and
/// centred on pixel centres (`+0.5`). `paint` clears `rect` to page colour before calling this;
/// this function draws only the mark's ink, and `ink` is the only state-dependent input.
fn paint_window_button(
    surface: &DibSurface,
    rect: RECT,
    control: CardControl,
    ink: [u8; 3],
    scale: f32,
) {
    let width = surface.width as i32;

    // Pixel-centre coordinates (`+0.5`): a stroke centred on a pixel centre covers whole pixels
    // rather than splitting them in half.
    let center_x = ((rect.left + rect.right) / 2) as f32 + 0.5;
    let center_y = ((rect.top + rect.bottom) / 2) as f32 + 0.5;
    let stroke = scaled(1, scale) as f32;

    // Marks live in the middle half of the box, a quarter of the side in from each edge: the dash
    // runs across that span and the close X's centreline endpoints sit on its corners.
    let side = (rect.right - rect.left) as f32;
    let inset = side / 4.0;

    match control {
        CardControl::AlwaysOnTop => {
            // Bounding box of every pixel the close X's `stroke_segment` strokes can touch:
            // centerline ends sit on pixel centres a quarter side in from each edge, and a stroke
            // paints every pixel whose centre is within `half_stroke + 0.5` of the line
            // (`stroke_segment`'s edge ramp), so the box snaps outward to whole pixels. The pin
            // reuses this box (rather than its own square) so it stands exactly as tall as the X
            // beside it. NOTE: `src/text/pin_chrome/primitives.rs::draw_pin_top` draws the
            // caption's version on the larger glyph square (`span` = 10 logical px vs this 8
            // logical px box at 100%).
            let reach = (stroke / 2.0).max(0.5) + 0.5;
            let mark = RECT {
                left: (rect.left as f32 + inset - reach).floor() as i32 + 1,
                top: (rect.top as f32 + inset - reach).floor() as i32 + 1,
                right: (rect.right as f32 - inset + reach - 1.0).ceil() as i32,
                bottom: (rect.bottom as f32 - inset + reach - 1.0).ceil() as i32,
            };

            let thick = stroke.round().max(1.0) as i32;
            let middle_x = (mark.left + mark.right) / 2;
            let middle_y = (mark.top + mark.bottom) / 2;
            // First row of the arrow head: one row below the ceiling, clamped inside the mark's
            // last row so a tiny mark draws the head at its bottom rather than outside (this `mark`
            // local, not the `fn mark` above).
            let head_top = (mark.top + thick + 1).min(mark.bottom - 1);

            // Ceiling: the mark's top `thick` rows, full mark width.
            fill_rect(
                surface,
                RECT {
                    left: mark.left,
                    top: mark.top,
                    right: mark.right,
                    bottom: (mark.top + thick).min(mark.bottom),
                },
                ink,
            );

            // Stem: from `head_top` to the mark's bottom row, `thick` wide, centred on `middle_x`.
            let stem_left = middle_x - thick / 2;
            fill_rect(
                surface,
                RECT {
                    left: stem_left.max(mark.left),
                    top: head_top,
                    right: (stem_left + thick).min(mark.right),
                    bottom: mark.bottom,
                },
                ink,
            );

            // Head: two `thick`-wide arms from the stem's top (`head_top`) out to the mark's
            // middle row.
            let tip = (middle_x as f32 + 0.5, head_top as f32 + 0.5);
            let arm = (((mark.right - mark.left) / 2) - thick - 1).max(1) as f32;
            for direction in [-1.0, 1.0] {
                stroke_segment(
                    card_pixels(surface),
                    width,
                    tip,
                    (
                        middle_x as f32 + 0.5 + direction * arm,
                        middle_y as f32 + 0.5,
                    ),
                    thick as f32,
                    ink,
                    1.0,
                );
            }
        }
        CardControl::Detach => {
            // Two overlapping windows, as
            // `src/text/pin_chrome/primitives.rs::draw_detached_window`: front window's full
            // outline plus back window's top and right edges. Edges are whole-pixel `fill_rect`
            // runs (sharp at every scale; a stroked edge is a ramp either side of itself), unlike
            // Minimize/Close which use `stroke_segment`. Marks stand inside the quarter-side inset,
            // aligned with the marks beside them.
            let thick = stroke.round().max(1.0) as i32;
            let quarter = inset as i32;
            let left = rect.left + quarter;
            let top = rect.top + quarter;
            let right = rect.right - quarter;
            let bottom = rect.bottom - quarter;
            // Back-window offset: `min(max(width / 4, 1), width / 2)` so the front window keeps
            // positive size.
            let step = ((right - left) / 4).max(1).min((right - left) / 2);

            // Front window: full outline, shifted down and left of the back window
            // (`front_left..front_right`, `front_top..front_bottom`).
            let (front_left, front_top) = (left, top + step);
            let (front_right, front_bottom) = (right - step, bottom);
            for edge in [
                RECT {
                    left: front_left,
                    top: front_top,
                    right: front_right,
                    bottom: front_top + thick,
                },
                RECT {
                    left: front_left,
                    top: front_bottom - thick,
                    right: front_right,
                    bottom: front_bottom,
                },
                RECT {
                    left: front_left,
                    top: front_top,
                    right: front_left + thick,
                    bottom: front_bottom,
                },
                RECT {
                    left: front_right - thick,
                    top: front_top,
                    right: front_right,
                    bottom: front_bottom,
                },
            ] {
                fill_rect(surface, edge, ink);
            }

            // Back window: top edge across the whole mark and right edge down to `bottom - step`
            // (the two edges the front window does not cover; a whole second outline would read as
            // one thicker square).
            fill_rect(
                surface,
                RECT {
                    left: left + step,
                    top,
                    right,
                    bottom: (top + thick).min(bottom),
                },
                ink,
            );
            fill_rect(
                surface,
                RECT {
                    left: (right - thick).max(left),
                    top: top + thick,
                    right,
                    bottom: bottom - step,
                },
                ink,
            );
        }
        CardControl::Minimize => {
            stroke_segment(
                card_pixels(surface),
                width,
                (center_x - inset, center_y),
                (center_x + inset, center_y),
                stroke,
                ink,
                1.0,
            );
        }
        CardControl::Close => {
            // Centreline endpoints on pixel centres a quarter side in from each corner: from the
            // first pixel clear of one corner to the last pixel clear of the opposite corner.
            let from_x = rect.left as f32 + inset + 0.5;
            let from_y = rect.top as f32 + inset + 0.5;
            let to_x = rect.right as f32 - inset - 1.0 + 0.5;
            let to_y = rect.bottom as f32 - inset - 1.0 + 0.5;
            stroke_segment(
                card_pixels(surface),
                width,
                (from_x, from_y),
                (to_x, to_y),
                stroke,
                ink,
                1.0,
            );
            stroke_segment(
                card_pixels(surface),
                width,
                (from_x, to_y),
                (to_x, from_y),
                stroke,
                ink,
                1.0,
            );
        }
        // Row/non-window controls (and the bar's Seek) are not drawn here: row buttons go through
        // `pin_chrome::paint_card_control` (`src/text/pin_chrome/transport.rs`), the bar through
        // `paint`.
        _ => {}
    }
}

// ----------------------------------------------------------------------- text

/// Plain `BODY_LEVEL` style used to measure facts/clock runs; drawn runs build
/// `plain_style(BODY_LEVEL)` inline with only `foreground` set, so widths match (width depends on
/// face, level and bold, not ink — `src/text/text_paint.rs::run_width`).
pub(super) fn body_style() -> TextStyle {
    plain_style(BODY_LEVEL)
}

/// `HEADER_LEVEL` bold style for the card's name. INVARIANT: `build_page`'s header run duplicates
/// this level + bold, and `src/text/audio_preview/card.rs::NameScroll::of` measures the name with
/// this style — keep both in sync or the measured and drawn widths drift.
pub(super) fn name_style() -> TextStyle {
    let mut style = plain_style(HEADER_LEVEL);
    style.bold = true;
    style
}

/// Width in pixels of `text` at `style`, via `src/text/text_paint.rs::run_width`.
///
/// WHY not `chars().count() * advance`: Consolas is fixed pitch only for the glyphs it carries and
/// has no CJK glyphs, so GDI substitutes a linked face with its own advances. `run_width` measures
/// any non-ASCII run through GDI and counts characters only for pure ASCII; a name counted by
/// characters would be judged to fit and then clipped at rest instead of scrolled (see
/// `src/text/audio_preview/card.rs::NameScroll::of`).
pub(super) fn text_width(style: &TextStyle, text: &str, advance: i32, scale: f32) -> i32 {
    crate::text::text_paint::run_width(style, text, advance, scale)
}
