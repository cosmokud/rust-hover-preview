//! The info panel a hover preview wears beside or around its media
//! (`Information -> Info Panel`).
//!
//! The panel is drawn from the same `ChromePalette` as the pin caption and the hover chrome bar,
//! so it follows the configured text theme — One Dark Pro on the dark side and Atom One Light on
//! the light one: the bar's own background, a hairline against the preview, the file's name in
//! the foreground ink, each fact's caption name in the theme's label blue and its value in the
//! numbers' ink, both pulled to a readable contrast against the panel's page. It carries the
//! file's name as a heading and the hover's verbosity-dependent facts under it, each fact
//! captioned with what it is.
//!
//! The columns modes flow the facts into one to five vertical columns. A column is as wide as
//! its widest line — the columns never share the window's width equally — and when the next
//! column does not fit the room left in the requested width, it wraps to a new row underneath the
//! columns already placed, growing the panel; the panel may run past the screen's edge when the
//! wrapped columns ask for more rows than the display has. A line wider than the window is still
//! laid out whole, so the area may widen past the preview rather than clipping the file's facts.
//! A requested width of zero lays the columns out at their natural width, which is what the
//! vertical (left/right) side asks for: the panel is as wide as its widest column and nothing
//! wraps. Nothing here reads the file or the setting: the facts are captured with the hover (see
//! `hover_chrome::prepare`) and this module only lays out and paints what it is handed.

use super::primitives::{
    caption_style, surface_pixels, ChromePalette, DpiScale, GdiTextMeasurer, TextMeasurer,
};
use crate::text::text_paint::{self, DibSurface};
use windows::Win32::Foundation::RECT;

/// Room kept between the panel's edge and its text, in logical pixels: the same left inset the
/// hover chrome bar keeps, so the footer's first character lines up under the bar's.
const PANEL_PADDING_PIXELS: f32 = 12.0;
/// Room above the first line and below the last.
const PANEL_VERTICAL_PADDING_PIXELS: f32 = 8.0;
/// Space between two lines of one column, below the cell the glyphs are drawn in.
const PANEL_LINE_GAP_PIXELS: f32 = 5.0;
/// Space between two columns placed side by side.
const PANEL_COLUMN_GAP_PIXELS: f32 = 24.0;

/// One line of the info panel, placed in the strip's own pixels.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct InfoPanelLine {
    pub(crate) text: String,
    pub(crate) x: i32,
    pub(crate) y: i32,
    /// The measured width of the line's text, which is what makes a column as wide as its
    /// widest line.
    pub(crate) width: i32,
    /// Whether this is the file's name rather than one of its facts.
    pub(crate) heading: bool,
}

/// A laid-out hover preview info panel: the surface it needs, every line in it, and the width of
/// each column the facts were flowed into in the order they were placed.
#[derive(Clone, Debug, PartialEq, Eq, Default)]
pub(crate) struct InfoPanelLayout {
    pub(crate) width: i32,
    pub(crate) height: i32,
    pub(crate) lines: Vec<InfoPanelLine>,
    pub(crate) column_widths: Vec<i32>,
}

/// One run of the info panel's text as a pointer selection sees it: its characters, the origin
/// its glyphs were drawn from, the cell they occupy and the column each character boundary falls
/// at, relative to `x`. It is built from the same layout the panel paints from so a press, a
/// drag and the highlight laid over the glyphs all agree about where the text is.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct InfoPanelTextLine {
    pub(crate) text: String,
    /// The left edge its glyphs were drawn from (the layout's left inset plus the one-pixel origin
    /// offset the painter gives every run).
    pub(crate) x: i32,
    pub(crate) y: i32,
    pub(crate) width: i32,
    pub(crate) height: i32,
    /// One entry per character boundary, from 0 to the run's measured width.
    pub(crate) offsets: Vec<i32>,
}

/// The text lines of a columns-mode info panel layout, in the order they were placed, with the
/// character-boundary columns a selection and a hit-test measure against.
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

/// The single-line info panel's drawn runs as one text line, in the order the bar writes them
/// (name, separator, facts), with the boundary columns taken from each run's own origin so the
/// glyphs, the highlight and a copy share one coordinate frame. A panel narrowed past every run
/// has no text and no line at all.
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

/// Lay the selection's wash over the panel surface: the pixels inside each rectangle are blended
/// toward the theme's accent, so the glyphs under it stay readable and the selected part of the
/// panel stands out on both the dark and the light theme.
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

/// Lay out an info panel at `width` and `dpi`: the file's name as a heading line, then `items`
/// flowed into `columns` vertical columns, each as wide as its widest line. A positive `width`
/// is the room the panel is asked to fit across (the preview's own width for a top/bottom
/// panel), and a column that does not fit wraps down to a new row. A `width` of zero or less
/// asks for the panel's natural width: the columns sit side by side and the panel is as wide as
/// they come out.
pub(crate) fn info_panel_layout(
    width: i32,
    dpi: u32,
    title: &str,
    items: &[String],
    columns: usize,
) -> InfoPanelLayout {
    info_panel_layout_with(&GdiTextMeasurer, width, dpi, title, items, columns)
}

/// The layout with the measurer handed in, so the flow and column widths are testable without a
/// screen or GDI.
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

    // The file's name is the first line, full stop, across the whole panel rather than inside
    // one of the columns: the facts below it are the file's, and the name is what they are about.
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

    // Split the facts into at most `columns` columns, balancing the lines: the earlier columns
    // take one more item where the count does not divide evenly, and a column with no item is no
    // column at all. The split is by line count rather than by width so every column is about as
    // tall as the next.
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

    // Flow the columns left to right, wrapping the next column to a new row below the ones in
    // front of it when it does not fit the room left in the preview's width. A single column wider
    // than the whole preview still gets its own row and widens the panel rather than being cut;
    // a single line wider than the window does the same.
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

/// Split a captioned fact into its caption name and its value: `Kind: Image` is `Kind: ` and
/// `Image`. A line with no caption separator is all value.
fn caption_split(text: &str) -> (&str, &str) {
    match text.find(": ") {
        Some(index) => text.split_at(index + 2),
        None => ("", text),
    }
}

/// Paint one captioned fact at `left` inside `rect`: the caption name (with its colon) in the
/// panel's caption ink and the value in the values' ink, returning the column the next run would
/// start at. A fact with no caption separator is painted whole in the value ink.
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

/// Paint a laid-out info panel into a surface of exactly `layout.width` by `layout.height`
/// in the chrome theme's palette. The background covers the whole surface (the whole preview
/// width and then some only where a column is wider than the window), the heading is drawn in
/// the foreground ink, each fact's caption name in the caption ink and its value in the values'
/// ink, and the pixels are sealed opaque after GDI has drawn so the layered strip carries the bar
/// whole.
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
        // The line's clipping box reaches the surface's right edge, as the chrome bar's does:
        // the drawing is suspended and filled with the bar's own background, so glyph overhang
        // past the measured width is not cut off and the same background harms nothing.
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

    /// A column is as wide as its own longest line, which is what makes the columns uneven, and
    /// each column sits a gap after the one before it.
    #[test]
    fn a_column_takes_the_width_of_its_widest_line_and_columns_do_not_share_width_equally() {
        let fake = FixedWidthMeasurer::new(8.0);
        let layout = info_panel_layout_with(&fake, 400, 96, "file.mkv", &items(), 2);

        // Items split 2/2: [A, BBBB] and [CC, DDDDDD], so the columns are 32 and 48 wide at 8 px
        // a character rather than each being half of some shared width.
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

    /// `One Column` stacks every fact in a single column at the panel's left inset.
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

    /// A requested width of zero asks for the panel's natural width: the columns sit side by
    /// side without wrapping and the panel is as wide as their widest lines need.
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

    /// A column that does not fit the room left by the preview's width wraps to a new row below
    /// the columns already placed, growing the panel down rather than sharing the width.
    #[test]
    fn a_column_too_wide_for_the_room_left_wraps_to_the_bottom() {
        let fake = FixedWidthMeasurer::new(8.0);
        let items: Vec<String> = ["AAAA", "BBBB", "CCCC", "DDDD"]
            .into_iter()
            .map(String::from)
            .collect();
        // Each column is 32 wide; with padding 12 each side the available width is 60, so only
        // one column fits in a row (12 + 32 = 44, plus gap 24 + 32 = 100 > 88).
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

    /// A line wider than the window is not cut: the panel surface grows past the preview width
    /// instead, which is the "it's all right if it goes past our screen" side of the rule.
    #[test]
    fn a_line_wider_than_the_window_widens_the_panel_rather_than_being_clipped() {
        let fake = FixedWidthMeasurer::new(8.0);
        let items = vec!["a very long fact line".to_string()];
        let layout = info_panel_layout_with(&fake, 80, 96, "name", &items, 2);
        assert!(layout.width > 80, "layout was {} wide", layout.width);
    }

    /// The real GDI measurer lays out the same structure the fake one pins: the heading and one
    /// line per fact, finite widths, and at least the preview's own width.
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

    /// The panel is painted from `ChromePalette`'s own colours: the surface's background is the
    /// theme's background, and a dark theme and a light theme paint the same panel visibly
    /// differently. Both bundled themes come through the same palette the pin caption uses, so a
    /// panel follows One Dark Pro and Atom One Light the way the rest of the chrome does.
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

    /// The two inks the info panel writes captioned facts in are different colors and both read
    /// against the panel's page on both bundled themes: One Dark Pro keeps its own numbers' ink
    /// and label blue, Atom One Light uses its cyan-blue for captions and its red-orange for
    /// values, and any ink under the contrast floor is pulled just far enough to clear it.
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

    /// A fact line is painted as two runs: changing the palette's caption ink moves only the
    /// caption name's pixels (`Kind: `) and changing its value ink moves only the value's
    /// (`Image`), so caption and value are visibly separate colors on the panel.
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

    /// The single-line Info Panel inks its captioned facts the way the columns panel does: the
    /// caption ink moves only the captions and the value ink only the values, while a bare
    /// Chrome Bar's facts stay a single numbers'-ink run.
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

    /// The selection wash touches only the pixels inside the rectangles it is handed: the panel's
    /// face outside them is unchanged, and the selected pixels are visibly different from both
    /// the page's background and the glyph ink.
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
