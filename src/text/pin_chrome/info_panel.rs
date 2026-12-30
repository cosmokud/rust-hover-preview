//! Info panel for hover previews and persisted pins (`Information → Info Panel`): columns-mode
//! layout/paint (heading + verbosity-dependent captioned facts `Label: value`) and text-line frames
//! for selection/hit-testing in both columns and single-line modes. Single-line painting lives in
//! `src/text/pin_chrome/caption.rs::paint_hover_info_panel`.
//!
//! Palette: face `palette.background`, 1px top/bottom hairlines `palette.hover(0.18)`, heading
//! `palette.foreground`; fact captions `ChromePalette::info_caption_ink()` (`palette.caption`) and
//! values `ChromePalette::info_value_ink()` (`palette.value`), both contrast-clamped to
//! `INFO_PANEL_CAPTION_CONTRAST` / `INFO_PANEL_VALUE_CONTRAST` (3.0:1) by
//! `src/text/pin_chrome/primitives.rs`.
//!
//! Columns modes: each column is its widest line (never equal-share of width); columns flow
//! left-to-right and a non-first column wraps to a new row when `x + column_width > width -
//! padding`, so oversized columns/lines widen the panel past `width` instead of clipping. `width
//! <= 0` lays out at natural width (no wrap; width = widest heading/column + 2*padding, min 1).
//! This module reads no file/config: callers supply facts
//! (`src/ui/preview_window/hover_chrome.rs::prepare` for hover,
//! `src/ui/preview_window/pin_info_panel.rs::sync` for the persisted pin panel).

use super::primitives::{
    caption_style, surface_pixels, ChromePalette, DpiScale, GdiTextMeasurer, TextMeasurer,
};
use crate::text::text_paint::{self, DibSurface};
use windows::Win32::Foundation::RECT;

/// Horizontal text inset from the panel edge. UNIT: logical pixels scaled by DPI; 12, same as
/// `src/text/pin_chrome/caption.rs::TITLE_PADDING_PIXELS` so panel and hover chrome bar align.
const PANEL_PADDING_PIXELS: f32 = 12.0;
/// Vertical padding above the first line and below the last. UNIT: logical pixels scaled by DPI.
const PANEL_VERTICAL_PADDING_PIXELS: f32 = 8.0;
/// Gap below each line's glyph cell inside a column (line step = cell + gap).
/// UNIT: logical pixels scaled by DPI.
const PANEL_LINE_GAP_PIXELS: f32 = 5.0;
/// Horizontal gap between adjacent columns. UNIT: logical pixels scaled by DPI.
const PANEL_COLUMN_GAP_PIXELS: f32 = 24.0;

/// One laid-out line in panel pixels (physical px at requested DPI).
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct InfoPanelLine {
    pub(crate) text: String,
    pub(crate) x: i32,
    pub(crate) y: i32,
    /// Measured text width in physical px; a column's width is the max over its lines.
    pub(crate) width: i32,
    /// True only for the file-name heading line.
    pub(crate) heading: bool,
}

/// Result of `info_panel_layout`: panel size in physical px, lines in placement order, and each
/// column's width in placement order (wrapped columns included; empty when there are no facts).
#[derive(Clone, Debug, PartialEq, Eq, Default)]
pub(crate) struct InfoPanelLayout {
    pub(crate) width: i32,
    pub(crate) height: i32,
    pub(crate) lines: Vec<InfoPanelLine>,
    pub(crate) column_widths: Vec<i32>,
}

/// One text run as selection/hit-testing sees it, built from the same layout the panel paints
/// from so highlight, hit-test and copy agree (`x` is the painter's `line.x + 1` origin).
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct InfoPanelTextLine {
    pub(crate) text: String,
    /// Left edge glyphs are drawn from: layout line `x + 1` (painter's 1px origin offset),
    /// panel px.
    pub(crate) x: i32,
    pub(crate) y: i32,
    pub(crate) width: i32,
    pub(crate) height: i32,
    /// One entry per `char` boundary relative to `x`: `[0, ..measured width]` (UTF-16 units are
    /// folded into their char's offset by `measure_run`).
    pub(crate) offsets: Vec<i32>,
}

/// Column-panel text lines for selection: skips empty lines, measures with `GdiTextMeasurer`
/// (`src/text/pin_chrome/primitives.rs::caption_style([0, 0, 0])` only picks face/level;
/// BODY_LEVEL cell height), width = `max(line.width, measured, 1)`. Caller:
/// `src/ui/preview_window/pin_info_panel.rs` selection state.
pub(crate) fn info_panel_text_lines(layout: &InfoPanelLayout, dpi: u32) -> Vec<InfoPanelTextLine> {
    let dpi_scale = DpiScale::from_dpi(dpi);
    let scale = dpi_scale.factor();
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    let style = caption_style([0, 0, 0]);
    let measurer = GdiTextMeasurer;
    layout
        .lines
        .iter()
        .filter(|line| !line.text.is_empty())
        .map(|line| {
            let offsets = measurer.measure_run(&style, &line.text, dpi_scale);
            let measured = offsets.last().copied().unwrap_or(0);
            InfoPanelTextLine {
                text: line.text.clone(),
                x: line.x + 1,
                y: line.y,
                width: line.width.max(measured).max(1),
                height: cell.max(1),
                offsets,
            }
        })
        .collect()
}

/// Single-line Info Panel runs (title, separator, detail from
/// `src/text/pin_chrome/caption.rs::hover_bar_text_layout`) merged into one `InfoPanelTextLine`:
/// boundary offsets are `run.left + 1 - origin + offset`, so
/// glyphs/highlight/copy share the bar's coordinates. Returns empty when no run is non-empty (panel
/// narrowed past every run or empty title/detail).
pub(crate) fn single_line_info_panel_text_lines(
    width: i32,
    height: i32,
    dpi: u32,
    title: &str,
    detail: &str,
) -> Vec<InfoPanelTextLine> {
    let layout = super::caption::hover_bar_text_layout(width, height, dpi, title, detail);
    let dpi_scale = DpiScale::from_dpi(dpi);
    let style = caption_style([0, 0, 0]);
    let measurer = GdiTextMeasurer;
    let runs = [
        layout.title.as_ref(),
        layout.separator.as_ref(),
        layout.detail.as_ref(),
    ];
    let mut text = String::new();
    let mut offsets: Vec<i32> = Vec::new();
    let mut origin = 0;
    let mut started = false;
    for run in runs.into_iter().flatten() {
        if run.text.is_empty() {
            continue;
        }
        let run_origin = run.left + 1;
        if !started {
            origin = run_origin;
            started = true;
            offsets.push(0);
        }
        for offset in measurer
            .measure_run(&style, &run.text, dpi_scale)
            .into_iter()
            .skip(1)
        {
            offsets.push(run_origin - origin + offset);
        }
        text.push_str(&run.text);
    }
    if !started {
        return Vec::new();
    }
    let width = offsets.last().copied().unwrap_or(0).max(1);
    vec![InfoPanelTextLine {
        text,
        x: origin,
        y: layout.top,
        width,
        height: layout.cell.max(1),
        offsets,
    }]
}

/// Blend the selection wash over pixels inside each rect: RGB = 32% existing + 68% wash where
/// wash = `blend(palette.background, palette.accent, 0.42)`; alpha untouched. Rects are clamped to
/// the surface; empty/clipped-out rects skipped. Caller: `pin_info_panel` selection painter.
pub(crate) fn paint_info_panel_selection(
    surface: &DibSurface,
    palette: &ChromePalette,
    rects: &[RECT],
) {
    if rects.is_empty() {
        return;
    }
    let width = surface.width as i32;
    let height = surface.height as i32;
    let length = surface.width as usize * surface.height as usize * 4;
    let wash = text_paint::blend(palette.background, palette.accent, 0.42);
    let pixels = unsafe { std::slice::from_raw_parts_mut(surface_pixels(surface), length) };
    for rect in rects {
        let left = rect.left.clamp(0, width);
        let right = rect.right.clamp(0, width);
        let top = rect.top.clamp(0, height);
        let bottom = rect.bottom.clamp(0, height);
        if left >= right || top >= bottom {
            continue;
        }
        for y in top..bottom {
            for x in left..right {
                let at = ((y as usize * surface.width as usize) + x as usize) * 4;
                let pixel = &mut pixels[at..at + 4];
                let blended = text_paint::blend([pixel[2], pixel[1], pixel[0]], wash, 0.68);
                pixel[0] = blended[2];
                pixel[1] = blended[1];
                pixel[2] = blended[0];
            }
        }
    }
}

/// Lay out the info panel with the real GDI measurer; see `info_panel_layout_with`.
/// CONTRACT: `width > 0` is a floor, not a cap (returned width >= requested); `width <= 0` gives
/// natural width (no wrapping).
pub(crate) fn info_panel_layout(
    width: i32,
    dpi: u32,
    title: &str,
    items: &[String],
    columns: usize,
) -> InfoPanelLayout {
    info_panel_layout_with(&GdiTextMeasurer, width, dpi, title, items, columns)
}

/// Layout core with injected `TextMeasurer` (tests use `FixedWidthMeasurer`).
/// Heading: optional title line at `(padding, vpadding)` spanning the full width; facts start below
/// at `heading_bottom`.
/// Columns: `column_count = columns.max(1).min(items.len().max(1))`; split by item count (earlier
/// columns take the remainder) to balance height, never by width; empty chunk produces no column.
/// Column width = max measured line width (>= 1); lines step by `cell + PANEL_LINE_GAP_PIXELS`.
/// CONTRACT: `wrapping = width.max(0) > 0` (i.e. `requested_width > 0`); a non-first column
/// wraps to `x = padding` on a new row when `x + column_width > requested_width - padding`;
/// rows stack by tallest `row_height`. Width = max(requested_width, title/columns right +
/// padding), never shrinks below `requested_width` when wrapping; oversized columns/lines
/// widen past it. Height = `max(last line bottom, vpadding) + vpadding`, floored at
/// `cell + 2*vpadding`.
fn info_panel_layout_with(
    measurer: &impl TextMeasurer,
    width: i32,
    dpi: u32,
    title: &str,
    items: &[String],
    columns: usize,
) -> InfoPanelLayout {
    let requested_width = width.max(0);
    let wrapping = requested_width > 0;
    let dpi_scale = DpiScale::from_dpi(dpi);
    let scale = dpi_scale.factor();
    let style = caption_style([0, 0, 0]);

    let padding = text_paint::scaled(PANEL_PADDING_PIXELS as i32, scale);
    let vpadding = text_paint::scaled(PANEL_VERTICAL_PADDING_PIXELS as i32, scale);
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    let line_step = cell + text_paint::scaled(PANEL_LINE_GAP_PIXELS as i32, scale);
    let column_gap = text_paint::scaled(PANEL_COLUMN_GAP_PIXELS as i32, scale);

    let mut lines = Vec::new();
    let mut max_right = requested_width;

    // Heading is not part of any column: full-width line at the top; facts start below it.
    let heading_bottom = if title.is_empty() {
        vpadding
    } else {
        let title_width = measurer.measure_width(&style, title, dpi_scale);
        lines.push(InfoPanelLine {
            text: title.to_string(),
            x: padding,
            y: vpadding,
            width: title_width,
            heading: true,
        });
        max_right = max_right.max(padding + title_width + padding);
        vpadding + line_step
    };

    // Balance by line count, not width: earlier columns take the remainder; empty chunk =
    // no column.
    let column_count = columns.max(1).min(items.len().max(1));
    let base = if items.is_empty() {
        0
    } else {
        items.len() / column_count
    };
    let extra = if items.is_empty() {
        0
    } else {
        items.len() % column_count
    };
    let mut chunks: Vec<&[String]> = Vec::with_capacity(column_count);
    let mut start = 0;
    for index in 0..column_count {
        let count = base + usize::from(index < extra);
        if count == 0 {
            continue;
        }
        chunks.push(&items[start..start + count]);
        start += count;
    }

    // Flow left-to-right; wrap a non-first column when `x + column_width > requested - padding`.
    // A too-wide first column/line never wraps or clips; it widens `max_right` past `requested`.
    let mut x = padding;
    let mut y = heading_bottom;
    let mut row_height = 0i32;
    let mut column_widths = Vec::new();
    for chunk in chunks {
        let column_width = chunk
            .iter()
            .map(|line| measurer.measure_width(&style, line, dpi_scale))
            .max()
            .unwrap_or(0)
            .max(1);
        let column_height = chunk.len() as i32 * line_step;
        if wrapping && x > padding && x + column_width > requested_width - padding {
            x = padding;
            y += row_height;
            row_height = 0;
        }
        for (index, text) in chunk.iter().enumerate() {
            let line_width = measurer.measure_width(&style, text, dpi_scale);
            lines.push(InfoPanelLine {
                text: text.clone(),
                x,
                y: y + index as i32 * line_step,
                width: line_width,
                heading: false,
            });
        }
        column_widths.push(column_width);
        x += column_width + column_gap;
        row_height = row_height.max(column_height);
        max_right = max_right.max(x - column_gap + padding);
    }

    let content_bottom = lines
        .iter()
        .map(|line| line.y + cell)
        .max()
        .unwrap_or(vpadding);
    let height = (content_bottom + vpadding).max(cell + vpadding * 2);
    InfoPanelLayout {
        width: max_right.max(1),
        height,
        lines,
        column_widths,
    }
}

/// Split `Label: value` at the first `": "`: returns `("Label: ", "value")`.
/// CONTRACT: no separator -> `("", text)` (painted whole in value ink).
fn caption_split(text: &str) -> (&str, &str) {
    match text.find(": ") {
        Some(index) => text.split_at(index + 2),
        None => ("", text),
    }
}

/// Paint one `Label: value` fact at `left` in `rect` through `RunPainter` (each run drawn at
/// `x + 1`): caption in `palette.info_caption_ink()`, value in `palette.info_value_ink()`,
/// background `palette.background`. Returns x after both runs. Empty pieces skipped; no separator
/// -> whole text in value ink.
#[allow(clippy::too_many_arguments)]
pub(super) fn paint_captioned_fact(
    painter: &mut text_paint::RunPainter,
    measurer: &impl TextMeasurer,
    palette: &ChromePalette,
    style: &text_paint::TextStyle,
    dpi_scale: DpiScale,
    text: &str,
    left: i32,
    rect: RECT,
) -> i32 {
    let (caption, value) = caption_split(text);
    let mut x = left;
    for (piece, ink) in [
        (caption, palette.info_caption_ink()),
        (value, palette.info_value_ink()),
    ] {
        if piece.is_empty() {
            continue;
        }
        let width = measurer.measure_width(style, piece, dpi_scale);
        painter.draw(
            piece,
            x + 1,
            RECT {
                left: x,
                right: rect.right,
                ..rect
            },
            style,
            ink,
            palette.background,
        );
        x += width;
    }
    x
}

/// Paint `layout` into `surface` (caller creates it `layout.width` x `layout.height`): fill
/// `palette.background`, 1px top/bottom hairlines `palette.hover(0.18)`, heading in
/// `palette.foreground` at `line.x + 1`, facts via `paint_captioned_fact`. Skips empty lines or
/// lines starting outside the surface. After GDI, seals every pixel alpha = 255 (layered window
/// needs an opaque panel; see module docs).
pub(crate) fn paint_info_panel(
    surface: &DibSurface,
    palette: &ChromePalette,
    layout: &InfoPanelLayout,
    dpi: u32,
) {
    let length = surface.width as usize * surface.height as usize * 4;
    let width = surface.width as i32;
    let height = surface.height as i32;

    text_paint::fill_rect(
        surface,
        RECT {
            left: 0,
            top: 0,
            right: width,
            bottom: height,
        },
        palette.background,
    );

    let hairline = palette.hover(0.18);
    text_paint::fill_rect(
        surface,
        RECT {
            left: 0,
            top: 0,
            right: width,
            bottom: 1.min(height),
        },
        hairline,
    );
    text_paint::fill_rect(
        surface,
        RECT {
            left: 0,
            top: height - 1,
            right: width,
            bottom: height,
        },
        hairline,
    );

    let dpi_scale = DpiScale::from_dpi(dpi);
    let scale = dpi_scale.factor();
    let heading_style = caption_style(palette.foreground);
    let detail_style = caption_style(palette.info_value_ink());
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    let measurer = GdiTextMeasurer;

    let mut painter = text_paint::RunPainter::new(surface, scale);
    for line in &layout.lines {
        if line.text.is_empty() || line.x >= width || line.y >= height {
            continue;
        }
        // Clip rect right = surface width (not measured line width) so glyph overhang is drawn;
        // ETO_OPAQUE refills the clip with `palette.background` (harmless, already background).
        let right = width;
        let bottom = (line.y + cell).min(height);
        if right <= line.x || bottom <= line.y {
            continue;
        }
        let text_rect = RECT {
            left: line.x,
            top: line.y,
            right,
            bottom,
        };
        if line.heading {
            painter.draw(
                &line.text,
                line.x + 1,
                text_rect,
                &heading_style,
                palette.foreground,
                palette.background,
            );
        } else {
            paint_captioned_fact(
                &mut painter,
                &measurer,
                palette,
                &detail_style,
                dpi_scale,
                &line.text,
                line.x,
                text_rect,
            );
        }
    }
    drop(painter);

    let pixels = unsafe { std::slice::from_raw_parts_mut(surface_pixels(surface), length) };
    for pixel in pixels.as_chunks_mut::<4>().0 {
        pixel[3] = 255;
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::text::pin_chrome::primitives::FixedWidthMeasurer;

    fn items() -> Vec<String> {
        ["A", "BBBB", "CC", "DDDDDD"]
            .into_iter()
            .map(String::from)
            .collect()
    }

    /// Column width comes from the widest line in that column (columns are not equal-shared);
    /// adjacent columns are `PANEL_COLUMN_GAP_PIXELS` apart.
    #[test]
    fn a_column_takes_the_width_of_its_widest_line_and_columns_do_not_share_width_equally() {
        let fake = FixedWidthMeasurer::new(8.0);
        let layout = info_panel_layout_with(&fake, 400, 96, "file.mkv", &items(), 2);

        // 4 items / 2 columns -> [A, BBBB] (32px) and [CC, DDDDDD] (48px) at 8px/char;
        // column 2 starts at 12 + 32 + 24.
        assert_eq!(layout.column_widths, vec![32, 48]);
        let facts: Vec<&InfoPanelLine> = layout.lines.iter().filter(|line| !line.heading).collect();
        assert_eq!(facts.len(), 4);
        assert_eq!(facts[0].text, "A");
        assert_eq!(facts[1].text, "BBBB");
        assert_eq!(facts[2].text, "CC");
        assert_eq!(facts[3].text, "DDDDDD");

        let padding = 12;
        assert_eq!(facts[0].x, padding);
        assert_eq!(facts[2].x, padding + 32 + 24);
        assert!(facts[0].y < facts[1].y);
        assert_eq!(facts[0].y, facts[2].y, "the two columns start on one line");
        assert!(
            facts[1].y > facts[2].y,
            "the second column's first line is beside the first"
        );
    }

    /// `OneColumn` stacks every fact in one column at `x = padding` (12px at 96 DPI).
    #[test]
    fn one_column_stacks_every_fact_in_a_single_column() {
        let fake = FixedWidthMeasurer::new(8.0);
        let layout = info_panel_layout_with(&fake, 400, 96, "file.mkv", &items(), 1);
        assert_eq!(layout.column_widths.len(), 1);
        let facts: Vec<&InfoPanelLine> = layout.lines.iter().filter(|line| !line.heading).collect();
        assert_eq!(facts.len(), 4);
        for (index, line) in facts.iter().enumerate() {
            assert_eq!(line.x, 12);
            if index > 0 {
                assert!(
                    line.y > facts[index - 1].y,
                    "fact {index} sits below the one before it"
                );
            }
        }
    }

    /// `width = 0` -> natural width: no wrap, columns side by side, panel width =
    /// `2*padding + widths + gaps` (112 here).
    #[test]
    fn a_zero_width_lays_the_columns_out_at_their_natural_width_without_wrapping() {
        let fake = FixedWidthMeasurer::new(8.0);
        let items: Vec<String> = ["AAAA", "BBBB", "CCCC", "DDDD"]
            .into_iter()
            .map(String::from)
            .collect();
        let layout = info_panel_layout_with(&fake, 0, 96, "name", &items, 2);
        assert_eq!(layout.column_widths, vec![32, 32]);
        let facts: Vec<&InfoPanelLine> = layout.lines.iter().filter(|line| !line.heading).collect();
        assert_eq!(facts[0].x, 12);
        assert_eq!(facts[2].x, 12 + 32 + 24);
        assert_eq!(
            facts[0].y, facts[2].y,
            "the second column sits beside the first rather than wrapping"
        );
        assert_eq!(
            layout.width,
            12 + 32 + 24 + 32 + 12,
            "the panel is as wide as its widest column plus the gaps and padding"
        );
    }

    /// A non-first column that would exceed `width - padding` wraps to a new row at `x = padding`,
    /// growing height instead of sharing width.
    #[test]
    fn a_column_too_wide_for_the_room_left_wraps_to_the_bottom() {
        let fake = FixedWidthMeasurer::new(8.0);
        let items: Vec<String> = ["AAAA", "BBBB", "CCCC", "DDDD"]
            .into_iter()
            .map(String::from)
            .collect();
        // Each column is 32px wide at 8px/char; requested 88 -> right limit 88 - 12 = 76.
        // Second column starts at x = 12 + 32 + 24 = 68; 68 + 32 = 100 > 76, so it wraps to x = 12.
        let layout = info_panel_layout_with(&fake, 88, 96, "name", &items, 2);

        assert_eq!(layout.column_widths, vec![32, 32]);
        let facts: Vec<&InfoPanelLine> = layout.lines.iter().filter(|line| !line.heading).collect();
        let heading = layout.lines.iter().find(|line| line.heading).unwrap();
        assert_eq!(facts[0].x, 12);
        assert_eq!(
            facts[2].x, 12,
            "the second column wraps back to the left edge"
        );
        assert!(
            facts[2].y > facts[0].y,
            "and is placed a row below the first"
        );
        assert!(heading.y < facts[0].y);
        assert!(layout.height > facts[0].y + 13);
    }

    /// Oversized line is not clipped: layout width grows past requested 80.
    #[test]
    fn a_line_wider_than_the_window_widens_the_panel_rather_than_being_clipped() {
        let fake = FixedWidthMeasurer::new(8.0);
        let items = vec!["a very long fact line".to_string()];
        let layout = info_panel_layout_with(&fake, 80, 96, "name", &items, 2);
        assert!(layout.width > 80, "layout was {} wide", layout.width);
    }

    /// Real GDI measurer: heading + one line per fact (5 lines), `width >= 400`, `height > 0`, two
    /// positive column widths.
    #[test]
    fn the_real_font_lays_the_heading_and_facts_out_in_columns() {
        let items: Vec<String> = ["Video", "1.4 GB", "1:42:07", "1920 × 1080"]
            .into_iter()
            .map(String::from)
            .collect();
        let layout = info_panel_layout(400, 96, "Quick 2019.mkv", &items, 2);
        assert_eq!(layout.lines.len(), 5);
        assert_eq!(layout.lines.iter().filter(|line| line.heading).count(), 1);
        assert_eq!(layout.lines[0].text, "Quick 2019.mkv");
        assert!(layout.width >= 400);
        assert!(layout.height > 0);
        assert_eq!(layout.column_widths.len(), 2);
        assert!(layout.column_widths.iter().all(|width| *width > 0));
    }

    /// Painted face = `palette.background` (BGRA, alpha 255); top row = hairline != face; glyph
    /// pixels differ from face; dark and light palette outputs differ.
    #[test]
    fn the_info_panel_is_painted_in_the_chrome_palettes_own_theme_colours() {
        let fake = FixedWidthMeasurer::new(8.0);
        let layout = info_panel_layout_with(&fake, 200, 96, "sample.png", &items(), 2);
        let surface =
            DibSurface::create(layout.width as u32, layout.height as u32).expect("a surface");
        let paint = |palette: &ChromePalette| {
            paint_info_panel(&surface, palette, &layout, 96);
            surface.pixels()
        };

        let dark = ChromePalette {
            background: [40, 44, 52],
            foreground: [171, 178, 191],
            accent: [86, 182, 194],
            blue: [97, 175, 239],
            caption: [97, 175, 239],
            number: [209, 154, 102],
            value: [209, 154, 102],
            dark: true,
        };
        let light = ChromePalette {
            background: [250, 250, 250],
            foreground: [56, 58, 66],
            accent: [1, 132, 188],
            blue: [64, 120, 242],
            caption: [1, 132, 188],
            number: [152, 104, 1],
            value: [228, 86, 73],
            dark: false,
        };

        let background_index = |layout: &InfoPanelLayout| {
            ((layout.height / 2) as usize * layout.width as usize + layout.width as usize - 1) * 4
        };
        let dark_pixels = paint(&dark);
        let dark_background = background_index(&layout);
        assert_eq!(
            &dark_pixels[dark_background..dark_background + 4],
            &[52, 44, 40, 255],
            "the dark panel's face is its palette's background (BGRA)"
        );
        assert_ne!(
            &dark_pixels[0..4],
            &[52, 44, 40, 255],
            "the hairline separates the panel from the preview"
        );
        assert!(
            dark_pixels
                .as_chunks::<4>()
                .0
                .iter()
                .any(|pixel| *pixel != [52, 44, 40, 255]),
            "the panel draws its name and facts over the background"
        );

        let light_pixels = paint(&light);
        let light_background = background_index(&layout);
        assert_eq!(
            &light_pixels[light_background..light_background + 4],
            &[250, 250, 250, 255],
            "the light panel's face is its palette's background (BGRA)"
        );
        assert_ne!(dark_pixels, light_pixels);
    }

    /// Both bundled palettes: dark value == `number` and caption == `blue`; light caption ==
    /// `[1, 132, 188]` (accent) and value == `[228, 86, 73]` (`value`, not `blue`); caption !=
    /// value;
    /// both inks clear `INFO_PANEL_*_CONTRAST - 1e-2`.
    #[test]
    fn the_info_panel_inks_are_distinct_and_readable_on_both_bundled_themes() {
        use crate::text::pin_chrome::primitives::{
            INFO_PANEL_CAPTION_CONTRAST, INFO_PANEL_VALUE_CONTRAST,
        };
        use crate::text::text_paint::contrast_ratio;

        let dark = ChromePalette {
            background: [40, 44, 52],
            foreground: [171, 178, 191],
            accent: [86, 182, 194],
            blue: [97, 175, 239],
            caption: [97, 175, 239],
            number: [209, 154, 102],
            value: [209, 154, 102],
            dark: true,
        };
        let light = ChromePalette {
            background: [250, 250, 250],
            foreground: [56, 58, 66],
            accent: [1, 132, 188],
            blue: [64, 120, 242],
            caption: [1, 132, 188],
            number: [152, 104, 1],
            value: [228, 86, 73],
            dark: false,
        };

        assert_eq!(
            dark.info_value_ink(),
            dark.number,
            "One Dark Pro's numbers' ink already reads on its page"
        );
        assert_eq!(
            dark.info_caption_ink(),
            dark.blue,
            "and so does its own label blue"
        );
        assert_eq!(
            light.info_caption_ink(),
            [1, 132, 188],
            "Atom One Light's caption is the palette's cyan-blue #0184BC as it is"
        );
        assert_eq!(
            light.info_value_ink(),
            [228, 86, 73],
            "and its value is the palette's red-orange #E45649 as it is"
        );
        assert_ne!(
            light.info_caption_ink(),
            light.blue,
            "the caption is not the label blue on the light theme"
        );

        for palette in [&dark, &light] {
            let caption = palette.info_caption_ink();
            let value = palette.info_value_ink();
            assert_ne!(
                caption, value,
                "a caption name and its value are never one color"
            );
            assert!(
                contrast_ratio(caption, palette.background) >= INFO_PANEL_CAPTION_CONTRAST - 1e-2,
                "the caption ink {caption:?} does not read on {:?}",
                palette.background
            );
            assert!(
                contrast_ratio(value, palette.background) >= INFO_PANEL_VALUE_CONTRAST - 1e-2,
                "the value ink {value:?} does not read on {:?}",
                palette.background
            );
        }
    }

    /// Caption/value inks are separate runs: changing caption ink moves only columns in `Kind: `;
    /// changing value ink moves only columns in `Image`; max caption column < min value column.
    #[test]
    fn the_info_panel_paints_caption_names_and_values_in_separate_inks() {
        let fake = FixedWidthMeasurer::new(8.0);
        let items = vec!["Kind: Image".to_string()];
        let layout = info_panel_layout_with(&fake, 200, 96, "sample.png", &items, 1);
        let surface =
            DibSurface::create(layout.width as u32, layout.height as u32).expect("a surface");
        let palette = |caption: [u8; 3], value: [u8; 3]| ChromePalette {
            background: [250, 250, 250],
            foreground: [56, 58, 66],
            accent: [1, 132, 188],
            blue: [64, 120, 242],
            caption,
            number: [152, 104, 1],
            value,
            dark: false,
        };
        let base = palette([1, 132, 188], [228, 86, 73]);
        paint_info_panel(&surface, &base, &layout, 96);
        let base_pixels = surface.pixels().to_vec();

        let changed_columns = |other: &ChromePalette| {
            paint_info_panel(&surface, other, &layout, 96);
            let pixels = surface.pixels();
            let mut columns: Vec<usize> = base_pixels
                .as_chunks::<4>()
                .0
                .iter()
                .zip(pixels.as_chunks::<4>().0.iter())
                .enumerate()
                .filter(|(_, (before, after))| before != after)
                .map(|(index, _)| index % layout.width as usize)
                .collect();
            columns.sort_unstable();
            columns.dedup();
            columns
        };

        let caption_columns = changed_columns(&palette([20, 40, 180], [228, 86, 73]));
        let value_columns = changed_columns(&palette([1, 132, 188], [20, 140, 40]));
        assert!(
            !caption_columns.is_empty(),
            "the caption name is painted in the caption ink"
        );
        assert!(
            !value_columns.is_empty(),
            "the value is painted in the value ink"
        );
        assert!(
            caption_columns.iter().max() < value_columns.iter().min(),
            "the caption {caption_columns:?} and value {value_columns:?} overlap"
        );
    }

    /// Single-line Info Panel uses caption/value inks like the columns panel; a bare
    /// `paint_hover_chrome` ignores both and draws all facts in the `number` ink.
    #[test]
    fn the_single_line_info_panel_separates_caption_names_from_their_values() {
        use crate::text::pin_chrome::{paint_hover_chrome, paint_hover_info_panel};

        let width = 700u32;
        let height = 30u32;
        let detail = "Kind: Image · Size: 6.0 MB · Resolution: 1920 × 1080";
        let palette = |caption: [u8; 3], value: [u8; 3], number: [u8; 3]| ChromePalette {
            background: [250, 250, 250],
            foreground: [56, 58, 66],
            accent: [1, 132, 188],
            blue: [64, 120, 242],
            caption,
            number,
            value,
            dark: false,
        };
        let surface = DibSurface::create(width, height).expect("a surface");
        let paint = |palette: &ChromePalette, captioned: bool| {
            if captioned {
                paint_hover_info_panel(&surface, palette, "sample.png", detail, 96);
            } else {
                paint_hover_chrome(&surface, palette, "sample.png", detail, 96, 255);
            }
            surface.pixels().to_vec()
        };

        let base = palette([1, 132, 188], [228, 86, 73], [152, 104, 1]);
        let captioned = paint(&base, true);
        assert_ne!(
            captioned,
            paint(&palette([20, 40, 180], [228, 86, 73], [152, 104, 1]), true),
            "the info panel's captions are painted in the caption ink"
        );
        assert_ne!(
            captioned,
            paint(&palette([1, 132, 188], [20, 140, 40], [152, 104, 1]), true),
            "and its values in the value ink"
        );

        let bar = paint(&base, false);
        assert_eq!(
            bar,
            paint(&palette([20, 40, 180], [228, 86, 73], [152, 104, 1]), false),
            "a bare chrome bar's facts ignore the caption ink"
        );
        assert_eq!(
            bar,
            paint(&palette([1, 132, 188], [20, 140, 40], [152, 104, 1]), false),
            "and the info panel's value ink"
        );
        assert_ne!(
            bar,
            paint(&palette([1, 132, 188], [228, 86, 73], [20, 140, 40]), false),
            "they are all drawn in the numbers' ink"
        );
    }

    /// Selection wash is clamped to its rects: inside a rect the pixel changes, outside it is
    /// unchanged, and alpha remains 255.
    #[test]
    fn the_selection_wash_changes_only_the_selected_pixels() {
        let fake = FixedWidthMeasurer::new(8.0);
        let layout = info_panel_layout_with(&fake, 200, 96, "sample.png", &items(), 2);
        let surface =
            DibSurface::create(layout.width as u32, layout.height as u32).expect("a surface");
        let palette = ChromePalette {
            background: [250, 250, 250],
            foreground: [56, 58, 66],
            accent: [1, 132, 188],
            blue: [64, 120, 242],
            caption: [1, 132, 188],
            number: [152, 104, 1],
            value: [228, 86, 73],
            dark: false,
        };
        paint_info_panel(&surface, &palette, &layout, 96);
        let before = surface.pixels().to_vec();
        let rect = RECT {
            left: 2,
            top: 2,
            right: 10,
            bottom: 8,
        };
        paint_info_panel_selection(&surface, &palette, &[rect]);
        let after = surface.pixels().to_vec();
        let inside = (2 * layout.width as usize + 2) * 4;
        assert_ne!(
            &before[inside..inside + 4],
            &after[inside..inside + 4],
            "a pixel inside the selection is covered by the wash"
        );
        let outside =
            ((layout.height as usize - 1) * layout.width as usize + layout.width as usize - 1) * 4;
        assert_eq!(
            &before[outside..outside + 4],
            &after[outside..outside + 4],
            "a pixel outside the selection is untouched"
        );
        assert_eq!(after[3], 255, "the panel stays opaque under the wash");
    }
}
