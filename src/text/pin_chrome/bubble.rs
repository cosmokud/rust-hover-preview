//! Marks a pinned window draws over its media: caption tooltip panel (`paint_tooltip`), collapse
//! bubble (`paint_bubble`), and failure mark (`paint_failure_mark`).
//!
//! UNIT: all paint into premultiplied BGRA layered-window pixels (`primitives::put`); panel/circle
//! fill and shadow go straight into the buffer. GOTCHA: GDI text has no alpha byte
//! (`src/text/pin_chrome.rs` module UNIT), so the tooltip name is drawn on a panel-sized
//! `DibSurface`, alpha-sealed there, and copied into the buffer by `composite_text_into`.
//!
//! Tooltip: normally drawn in the window buffer below the caption strip (`tooltip_layout`); text
//! tooltips (non-button anchors) and any tooltip over a full-mode document viewer are attempted in
//! the pin's own layered popup instead, falling back to the window buffer when the popup cannot be
//! made (`src/ui/preview_window/paint.rs::paint_pin_tooltip_in_a_popup`).
//!
//! Bubble: face = `palette.background` (or the picture inside it), ring = caller ring / picture's
//! `average_color` / `palette.accent`; `BubbleMark` is drawn on `BubbleArt::None` and Play/Pause
//! also over art. Failure mark is built, never decoded or cached
//! (`src/ui/preview_window/pin_walk.rs::unplayable_media`).

use super::primitives::{
    caption_style, draw_cross, fill_box, fill_disc, fill_round_rect, fill_triangle, put,
    stroke_round_rect, surface_pixels, ChromePalette,
};
use crate::text::text_paint::{self, DibSurface};
use windows::Win32::Foundation::RECT;

/// Tooltip geometry in logical pixels (multiplied by `DpiScale::factor`):
/// `TOOLTIP_PADDING_PIXELS` = padding each side of the text and total vertical padding,
/// `TOOLTIP_GAP_PIXELS` = standoff below the caption strip, `TOOLTIP_RADIUS` = panel corner radius.
pub(super) const TOOLTIP_PADDING_PIXELS: f32 = 8.0;
pub(super) const TOOLTIP_GAP_PIXELS: f32 = 6.0;
pub(super) const TOOLTIP_RADIUS: f32 = 4.0;

/// Unclamped tooltip panel size at `dpi` for text measured `text_width`:
/// `(text_width + 2 * padding, cell + padding)` in physical pixels, where
/// `padding = scaled(TOOLTIP_PADDING_PIXELS)` and `cell = scaled(LEVEL_FONT_PIXELS[BODY_LEVEL])`
/// (`text_paint::scaled` rounds and floors at 1). Caller clamps width to available room
/// (`src/ui/preview_window/paint.rs::paint_pin_tooltip_in_a_popup`).
pub(crate) fn tooltip_panel_size(text_width: i32, dpi: u32) -> (i32, i32) {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let padding = text_paint::scaled(TOOLTIP_PADDING_PIXELS as i32, scale);
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );

    (text_width + padding * 2, cell + padding)
}

/// Vertical standoff below the caption strip in physical pixels at `dpi`:
/// `scaled(TOOLTIP_GAP_PIXELS)` (min 1).
pub(crate) fn tooltip_gap(dpi: u32) -> i32 {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    text_paint::scaled(TOOLTIP_GAP_PIXELS as i32, scale)
}

/// Drop shadow under a tooltip panel in physical pixels at `dpi`: `(2.0 * scale).round().max(1.0)`.
/// GOTCHA: the same formula is recomputed inline in `paint_tooltip` and in
/// `src/text/pin_chrome/find_bar.rs::tooltip_shape` (keep all in sync); the tooltip popup sizes
/// its window to `panel_height + tooltip_shadow(dpi)` so the shadow rows are not clipped
/// (`src/ui/preview_window/paint.rs::paint_pin_tooltip_in_a_popup`).
pub(crate) fn tooltip_shadow(dpi: u32) -> i32 {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    (2.0 * scale).round().max(1.0) as i32
}

/// Tooltip panel rect in window coordinates, or `None` when it does not fit.
/// CONTRACT: `top = caption_height + tooltip_gap(dpi)`; width = `tooltip_panel_size(...).0`
/// clamped to `width.max(0)`; `None` if panel width/height <= 0 or `top + panel_height > height`
/// (never clipped at the bottom). Horizontally centred under `anchor`, then clamped to
/// `0..=(width - panel_width)`.
/// WHY below the strip over the media: a tooltip inside the caption bar would cover the
/// neighbouring buttons it must not hide; the volume popup floats outside its own button for the
/// same reason (`src/text/pin_chrome/transport.rs::popup_from_button`).
pub(crate) fn tooltip_layout(
    width: i32,
    height: i32,
    caption_height: i32,
    anchor: RECT,
    text_width: i32,
    dpi: u32,
) -> Option<RECT> {
    let gap = tooltip_gap(dpi);
    let (unclamped_width, panel_height) = tooltip_panel_size(text_width, dpi);
    let panel_width = unclamped_width.min(width.max(0));
    // Panel hangs below the caption, so the fit check is measured from the strip bottom
    // (`top + panel_height > height`), not simply `panel_height > height`.
    let top = caption_height + gap;
    if panel_width <= 0 || panel_height <= 0 || top + panel_height > height {
        return None;
    }

    // Centre under `anchor`, then clamp inside the window's left/right edges.
    let left =
        ((anchor.left + anchor.right - panel_width) / 2).clamp(0, (width - panel_width).max(0));

    Some(RECT {
        left,
        top,
        right: left + panel_width,
        bottom: top + panel_height,
    })
}

/// One caption tooltip text run as `paint_tooltip` consumes it.
///
/// Fields travel together because width, face, scale and surface must be one answer: a width
/// measured in one font/surface and a run drawn in another would clip or overflow the panel.
pub(crate) struct TooltipText<'a> {
    pub(crate) text: &'a str,
    /// Measured text width in physical pixels for the face/scale `paint_tooltip` draws at, from
    /// `src/text/pin_chrome/caption.rs::measure_caption_text`.
    pub(crate) width: i32,
    /// Panel-sized DIB surface (owns a GDI DC; the layered window buffer has none).
    pub(crate) surface: &'a DibSurface,
    /// Window-buffer coordinates of the surface's `(0, 0)`; `paint_tooltip` subtracts it when
    /// writing into the surface and `composite_text_into` adds it back when copying into `out`.
    pub(crate) origin: (i32, i32),
}

/// Paint a caption tooltip panel and its text into premultiplied BGRA `buffer` (stride `width`).
/// `panel` and `origin` are window-buffer coordinates; `scale` = DPI factor (callers pass
/// `dpi / 96.0`, tests 1.0). No-op if text is empty or panel rect is empty.
///
/// Panel shadow, fill and outline go straight into `buffer`; the name cannot (GDI needs a DC),
/// so it is drawn into `name.surface`, alpha-sealed there, then copied over `panel` by
/// `composite_text_into`.
pub(crate) fn paint_tooltip(
    buffer: &mut [u8],
    width: i32,
    palette: &ChromePalette,
    panel: RECT,
    name: TooltipText<'_>,
    scale: f32,
) {
    let TooltipText {
        text,
        width: text_width,
        surface,
        origin,
    } = name;
    if text.is_empty() || panel.right <= panel.left || panel.bottom <= panel.top {
        return;
    }

    let padding = text_paint::scaled(TOOLTIP_PADDING_PIXELS as i32, scale);
    let radius = (TOOLTIP_RADIUS * scale).max(1.0);
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );

    // Panel: flat fill `palette.hover(0.0)` (== `palette.background`), outline `palette.hover(0.30)`
    // (background blended 30% toward white on dark themes / black on light) about 1 logical px
    // thick, and a black 0.32 shadow = the same rect shifted down `shadow` px. Flat, not shaded:
    // the text run over it is one flat colour and a gradient would shade the letters.
    let shadow = (2.0 * scale).round().max(1.0) as i32;
    fill_round_rect(
        buffer,
        width,
        RECT {
            left: panel.left,
            top: panel.top + shadow,
            right: panel.right,
            bottom: panel.bottom + shadow,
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

    let style = caption_style(palette.foreground);

    // Run box in surface coords (`- origin`): height `cell`, left `padding`, right
    // `min(panel.left + padding + text_width, panel.right)`; background `palette.hover(0.0)` ==
    // panel fill.
    let top = panel.top + ((panel.bottom - panel.top - cell) / 2).max(0);
    let rect = RECT {
        left: panel.left - origin.0,
        top: top - origin.1,
        right: (panel.left + padding + text_width.max(0)).min(panel.right) - origin.0,
        bottom: (top + cell).min(panel.bottom) - origin.1,
    };
    let mut painter = text_paint::RunPainter::new(surface, scale);
    painter.draw(
        text,
        panel.left + padding - origin.0,
        rect,
        &style,
        palette.foreground,
        palette.hover(0.0),
    );

    // GOTCHA: GDI leaves alpha 0 on every pixel it writes (`src/text/pin_chrome.rs` module UNIT),
    // and the run paints its whole box; seal alpha to 255 over the clipped box in the surface.
    // `caption::paint_caption` seals its own strip the same way; this text is on its own
    // panel-sized surface, not the caption's.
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

    // Copy the panel's share of the panel-sized surface into `buffer`; surface bytes outside
    // `panel` are blank and must not reach the buffer.
    composite_text_into(surface, buffer, width, panel, origin);
}

/// Copy text-run pixels from `surface` into premultiplied BGRA `out` (stride `width`), clipped
/// to `panel` and to the surface rect at `origin` (window coords of surface `(0, 0)`).
/// CONTRACT: source alpha 0 leaves `out` untouched (run coverage separates letters from the box
/// background); otherwise each channel = `drawn + under * (255 - alpha) / 255` clamped to 255 and
/// `out.a = 255` (assumes `panel` is opaque). Rows whose byte range overflows either slice are
/// skipped. XREF: `src/text/pin_chrome/menu.rs::paint_menu_popup_at` reuses this for menu labels.
pub(super) fn composite_text_into(
    surface: &DibSurface,
    out: &mut [u8],
    width: i32,
    panel: RECT,
    origin: (i32, i32),
) {
    let source = unsafe {
        std::slice::from_raw_parts(
            surface.bits(),
            surface.width as usize * surface.height as usize * 4,
        )
    };
    let surface_height = surface.height as i32;
    let surface_width = surface.width as i32;
    let top = panel.top.max(origin.1);
    let bottom = panel.bottom.min(origin.1.saturating_add(surface_height));
    let left = panel.left.max(origin.0);
    let right = panel.right.min(origin.0.saturating_add(surface_width));

    for y in top..bottom {
        let source_y = y - origin.1;
        let from = (source_y as usize * surface.width as usize + (left - origin.0) as usize) * 4;
        let to = (y as usize * width as usize + left as usize) * 4;
        let count = ((right - left).max(0) as usize) * 4;
        if from + count > source.len() || to + count > out.len() {
            // Skip a row whose byte range exceeds either slice; the other rows still copy.
            continue;
        }

        for (pixel, drawn) in out[to..to + count]
            .as_chunks_mut::<4>()
            .0
            .iter_mut()
            .zip(source[from..from + count].as_chunks::<4>().0)
        {
            let alpha = drawn[3] as u32;
            if alpha == 0 {
                continue;
            }
            for channel in 0..3 {
                let over = drawn[channel] as u32;
                let under = pixel[channel] as u32;
                pixel[channel] = (over + (under * (255 - alpha)) / 255).min(255) as u8;
            }
            pixel[3] = 255;
        }
    }
}

/// Mark a bubble carries when it has no picture inside (`BubbleArt::None`); Play/Pause are also
/// drawn over art (`BubbleMark::is_playback`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum BubbleMark {
    /// Playing media (`Video | NativeVideo | Audio`, playing): right-pointing triangle.
    Play,
    /// Paused media (same kinds, not playing): two bars.
    Pause,
    /// Text-page kinds (`MediaType::Text | Archive | Peazip`; see
    /// `src/ui/preview_window/media_types.rs::MediaType::bubble_mark`): three text lines.
    Page,
    /// Default mark for every other kind (pictures, documents, books, ...): one accent dot.
    Picture,
}

impl BubbleMark {
    /// Whether this is a playback mark: the only marks drawn *over* a picture as well as on a bare
    /// face (`paint_bubble`); over art they also get a dark scrim disc behind them.
    pub(crate) fn is_playback(self) -> bool {
        matches!(self, Self::Play | Self::Pause)
    }
}

/// Bars in a bubble's meter, and bands in the audio meter (`audio_meter::BARS` is bound to this
/// constant).
/// UNIT: 7 = low-to-high bands of `src/ui/preview_window/audio_meter.rs::BAND_EDGES`
/// (40 Hz..20 kHz); `draw_histogram` sets bar width = gap = `max(2, inner / BUBBLE_BARS)` px.
pub(crate) const BUBBLE_BARS: usize = 7;

/// What a bubble draws inside its ring when the pin has something to show (`paint_bubble`).
/// The picture is borrowed: a bubble of a decoded video frame shows that frame's own bytes rather
/// than copying them (`src/ui/preview_window/pin_bubble.rs::bubble_art`).
/// The bars are passed separately to `paint_bubble`, not held here: a picture is part of the file,
/// while the bars are this app's own sound drawn over it (including over a playing film frame).
pub(crate) enum BubbleArt<'a> {
    /// BGRA picture `width × height` (current callers pass `side × side`:
    /// `src/ui/preview_window/pin_bubble.rs::bubble_art`); `ring` overrides the ring colour.
    ///
    /// `ring`: `Some(rgb)` for live film frames = the still's `average_color`, so a ring over a
    /// moving picture stays one colour (`BubbleArtOwned::Picture` in
    /// `src/ui/preview_window/pin_bubble.rs`); `None` = picture's own `average_color`.
    Picture {
        pixels: &'a [u8],
        width: u32,
        height: u32,
        ring: Option<[u8; 3]>,
    },
    /// No art: face + mark only.
    None,
}

/// Paint the collapse bubble: circular face, ring, optional picture (`BubbleArt`), optional `bars`
/// meter, mark, and drop shadow, into premultiplied BGRA `buffer` (stride `width`, size
/// `width × height`; zeroed here).
/// UNIT: `scale = (width / 44.0).clamp(0.5, 4.0)` (`44` = `PIN_BUBBLE_PIXELS` in
/// `src/ui/preview_window/pin_chrome_layout.rs`); radius = `min(width, height) / 2 - 1`; ring
/// thickness = `(1.6 * scale).clamp(1.0, 4.0)`. Painted directly (no GDI, no `DibSurface`).
pub(crate) fn paint_bubble(
    buffer: &mut [u8],
    width: u32,
    height: u32,
    palette: &ChromePalette,
    art: BubbleArt<'_>,
    bars: [f32; BUBBLE_BARS],
    mark: BubbleMark,
) {
    let width = width as i32;
    let height = height as i32;
    let scale = (width as f32 / 44.0).clamp(0.5, 4.0);

    let radius = (width.min(height) as f32) / 2.0 - 1.0;
    let center = (width as f32 / 2.0, height as f32 / 2.0);
    let ring_thickness = (1.6 * scale).clamp(1.0, 4.0);

    // Ring colour: caller's `ring`, else `average_color(pixels)` (the picture's own mean), else
    // `palette.accent` when there is no picture or it is fully transparent (`average_color` None).
    let ring = match &art {
        BubbleArt::Picture {
            ring: Some(ring), ..
        } => *ring,
        BubbleArt::Picture { pixels, .. } => average_color(pixels).unwrap_or(palette.accent),
        _ => palette.accent,
    };

    buffer.fill(0);

    let inner = radius - ring_thickness;

    // Drop shadow: disc at `radius + shadow_spread`, offset down `shadow_offset`
    // (`1.5 * scale` each, min 1 px), black at 0.35 peak coverage.
    let shadow_offset = (1.5 * scale).max(1.0);
    let shadow_spread = (1.5 * scale).max(1.0);
    for y in 0..height {
        for x in 0..width {
            let (dx, dy) = (x as f32 + 0.5 - center.0, y as f32 + 0.5 - center.1);
            let dy = dy - shadow_offset;
            let distance = (dx * dx + dy * dy).sqrt();
            let coverage =
                ((radius + shadow_spread - distance) / shadow_spread).clamp(0.0, 1.0) * 0.35;
            if coverage > 0.0 {
                put(buffer, width, x, y, [0, 0, 0], coverage);
            }
        }
    }

    for y in 0..height {
        for x in 0..width {
            let dx = x as f32 + 0.5 - center.0;
            let dy = y as f32 + 0.5 - center.1;
            let distance = (dx * dx + dy * dy).sqrt();

            // Outer disc coverage (`radius`, the bubble) and face coverage (`inner`, inside the
            // ring), each a 1px ramp: `share = face_coverage / coverage` is the face share, the
            // rest is ring (same outer-minus-inner rule as `stroke_round_rect`).
            let coverage = (radius - distance + 0.5).clamp(0.0, 1.0);
            if coverage <= 0.0 {
                continue;
            }
            let face_coverage = (inner - distance + 0.5).clamp(0.0, 1.0);

            // Picture sample where `face_coverage > 0`, mapping the face square (`inner * 2` =
            // face diameter) onto the whole picture; u/v clamped to 0..0.999.
            let sample = match &art {
                BubbleArt::Picture {
                    pixels,
                    width: picture_width,
                    height: picture_height,
                    ..
                } if face_coverage > 0.0 => {
                    let u = ((x as f32 + 0.5 - center.0) / (inner * 2.0) + 0.5).clamp(0.0, 0.999);
                    let v = ((y as f32 + 0.5 - center.1) / (inner * 2.0) + 0.5).clamp(0.0, 0.999);
                    sample_picture(pixels, *picture_width, *picture_height, u, v)
                }
                _ => None,
            };

            // Mix ring and inside colour before writing: `share >= 1` = inside only, else
            // `blend(ring, inside, share)`. Mixing once avoids a seam where two partial-coverage
            // writes would let the desktop show through the ring/face boundary.
            let (inside, face_alpha) = sample.map_or((palette.background, 1.0), |sample| {
                ([sample[0], sample[1], sample[2]], sample[3] as f32 / 255.0)
            });
            let share = face_coverage / coverage;
            let colour = if share >= 1.0 {
                inside
            } else {
                text_paint::blend(ring, inside, share)
            };

            // Alpha = `coverage * face_alpha` (`face_alpha` = sample alpha/255, or 1.0 with no
            // sample); `put` premultiplies, so a transparent frame stays transparent while the
            // bubble edge stays antialiased over the desktop.
            let alpha = coverage * face_alpha;

            put(buffer, width, x, y, colour, alpha);
        }
    }

    // Bars drawn before the mark (the mark goes over them and over any picture). Color is
    // `palette.accent`, not the picture-derived ring: bars in the frame's own average colour would
    // vanish against the frame they were averaged from.
    if bars.iter().any(|bar| *bar > 0.0) {
        draw_histogram(
            buffer,
            width,
            center,
            radius - ring_thickness,
            palette.accent,
            bars,
        );
    }

    // Mark drawn when there is no art, or when the mark is Play/Pause (over art).
    if matches!(&art, BubbleArt::None) || mark.is_playback() {
        if !matches!(&art, BubbleArt::None) {
            // Scrim behind a mark over art: black disc of radius `inner * 0.5` (half the face) at
            // 0.35 coverage, so the glyph reads on bright frames without hiding the picture. Bare
            // faces (`BubbleArt::None`) skip it: the glyph contrasts with `palette.background`.
            fill_disc(
                buffer,
                width,
                center.0,
                center.1,
                (radius - ring_thickness) * 0.5,
                [0, 0, 0],
                0.35,
            );
        }

        paint_mark(
            buffer,
            width,
            center,
            radius - ring_thickness,
            palette.foreground,
            palette.accent,
            mark,
        );
    }
}

/// Sample a `width × height` BGRA picture at normalized `(u, v)`, bilinear over the four
/// surrounding pixels.
/// CONTRACT: returns straight RGB + alpha (RGB order, unlike the BGRA input); corners are weighted
/// by `alpha * bilinear weight` (premultiplied-space average) so transparent neighbours do not
/// darken the cut edge; `None` when width/height is 0, corners are absent, or total coverage is 0
/// (caller falls back to the face: a hole must not become a hole in the circle).
fn sample_picture(pixels: &[u8], width: u32, height: u32, u: f32, v: f32) -> Option<[u8; 4]> {
    if width == 0 || height == 0 {
        return None;
    }

    // Map (u, v) to picture pixels with centres at +0.5 (same convention as `paint_bubble`); u/v
    // are < 1 so left/top stay in range, right/bottom clamp to width-1/height-1.
    let x = (u * width as f32 - 0.5).max(0.0);
    let y = (v * height as f32 - 0.5).max(0.0);
    let across = x - x.floor();
    let down = y - y.floor();
    let left = x.floor() as u32;
    let top = y.floor() as u32;
    let right = (left + 1).min(width - 1);
    let bottom = (top + 1).min(height - 1);

    let mut share = 0.0;
    let mut sum = [0.0f32; 3];
    for (column, row, corner) in [
        (left, top, (1.0 - across) * (1.0 - down)),
        (right, top, across * (1.0 - down)),
        (left, bottom, (1.0 - across) * down),
        (right, bottom, across * down),
    ] {
        let index = (row as usize * width as usize + column as usize) * 4;
        let Some(pixel) = pixels.get(index..index + 4) else {
            continue;
        };

        let coverage = pixel[3] as f32 / 255.0 * corner;
        sum[0] += pixel[2] as f32 * coverage;
        sum[1] += pixel[1] as f32 * coverage;
        sum[2] += pixel[0] as f32 * coverage;
        share += coverage;
    }

    (share > 0.0).then(|| {
        [
            (sum[0] / share).round() as u8,
            (sum[1] / share).round() as u8,
            (sum[2] / share).round() as u8,
            (share.min(1.0) * 255.0).round() as u8,
        ]
    })
}

/// Mean colour of a BGRA picture, sampled rather than walked whole so a collapse never stalls on a
/// 4K frame: `step = max(1, (pixels.len() / 4) / 4096)` → at most ~4097 samples.
/// CONTRACT: returns RGB order (palette order, not BGRA); pixels with alpha 0 are skipped; `None`
/// for empty input or a fully transparent picture (caller falls back to `palette.accent`).
pub(crate) fn average_color(pixels: &[u8]) -> Option<[u8; 3]> {
    let count = pixels.len() / 4;
    if count == 0 {
        return None;
    }

    let step = (count / 4096).max(1);

    // Buffer is BGRA, palette is RGB: summing R from byte 2 yields [R, G, B] directly for
    // ring/blend.
    let mut sum = [0u32; 3];
    let mut seen = 0u32;

    for index in (0..count).step_by(step) {
        let pixel = &pixels[index * 4..index * 4 + 4];
        if pixel[3] == 0 {
            continue;
        }

        sum[0] += pixel[2] as u32;
        sum[1] += pixel[1] as u32;
        sum[2] += pixel[0] as u32;
        seen += 1;
    }

    (seen > 0).then(|| {
        [
            (sum[0] / seen) as u8,
            (sum[1] / seen) as u8,
            (sum[2] / seen) as u8,
        ]
    })
}

/// Draw `BUBBLE_BARS` vertical bars centred on `center` within `inner` (face radius, pixels),
/// lowest band left; `bars[i]` is a 0..=1 level and 0 draws nothing. Bars are opaque `color`.
/// CONTRACT: a pixel is written only if its centre is within `inner` of `center`, so no bar can
/// spill past the face into the ring or outside the bubble (`paint_bubble`).
/// XREF: band order/count matches `src/ui/preview_window/audio_meter.rs::BAND_EDGES` /
/// `output_bands` (low to high).
fn draw_histogram(
    buffer: &mut [u8],
    width: i32,
    center: (f32, f32),
    inner: f32,
    color: [u8; 3],
    bars: [f32; BUBBLE_BARS],
) {
    // Bar width = gap = `max(2.0, inner * 2 / (BUBBLE_BARS * 2))` (= inner / 7) px; row total =
    // `BUBBLE_BARS * bar + (BUBBLE_BARS - 1) * gap`, centred on `center.0`.
    let bar_width = (inner * 2.0 / (BUBBLE_BARS as f32 * 2.0)).max(2.0);
    let gap = bar_width;
    let total = BUBBLE_BARS as f32 * bar_width + (BUBBLE_BARS - 1) as f32 * gap;
    let mut left = center.0 - total / 2.0;

    for level in bars {
        let level = level.clamp(0.0, 1.0);

        // Level 0 draws no bar (a gap, not a zero-height bar).
        if level > 0.0 {
            // Half-height = `inner * 0.9 * level`: 0.9 keeps a full-level bar short of the ring;
            // top/bottom are rounded to whole rows around `center.1`.
            let half = inner * 0.9 * level;
            let top = (center.1 - half).round() as i32;
            let bottom = (center.1 + half).round() as i32;

            // Any non-zero level draws at least one row: `bottom.max(top + 1)`.
            for x in (left.round() as i32)..((left + bar_width).round() as i32) {
                for y in top..bottom.max(top + 1) {
                    let dx = x as f32 + 0.5 - center.0;
                    let dy = y as f32 + 0.5 - center.1;
                    if (dx * dx + dy * dy).sqrt() <= inner {
                        put(buffer, width, x, y, color, 1.0);
                    }
                }
            }
        }

        left += bar_width + gap;
    }
}

/// Fallback meter for machines that cannot read process loopback (`output_bands` returns None →
/// `BubbleArtOwned::Level`): 7 bars = `level * (0.35 + 0.65 * (0.5 + 0.5 * sin(phase + index *
/// 0.9)))`.
/// UNIT: `level` 0..=1, `phase` in radians (wall-clock: `BUBBLE_PHASE_RADIANS_PER_SECOND`); each
/// bar ranges 0.35*level..=level; `level == 0` draws no bars.
/// XREF: `src/ui/preview_window/pin_bubble.rs::bubble_art`, `render_pin_bubble`.
pub(crate) fn peak_bars(level: f32, phase: f32) -> [f32; BUBBLE_BARS] {
    let mut bars = [0.0; BUBBLE_BARS];

    for (index, bar) in bars.iter_mut().enumerate() {
        *bar = level * (0.35 + 0.65 * (0.5 + 0.5 * (phase + index as f32 * 0.9).sin()));
    }

    bars
}

/// Coverage for the Play/Pause mark shapes: 0.8, so a frame, meter, or bare face reads through.
/// Page/Picture marks draw at 1.0 (see `paint_mark`).
const MARK_OPACITY: f32 = 0.8;

/// Draw `mark` centred at `center` inside the face (`inner` = face radius, pixels); glyph size =
/// `(inner * 0.62).max(4.0)`. Play/Pause at `MARK_OPACITY`, Page at 1.0, Picture dot at full
/// coverage in `accent`.
fn paint_mark(
    buffer: &mut [u8],
    width: i32,
    center: (f32, f32),
    inner: f32,
    foreground: [u8; 3],
    accent: [u8; 3],
    mark: BubbleMark,
) {
    let size = (inner * 0.62).max(4.0);
    match mark {
        BubbleMark::Play => {
            // Right-pointing triangle via `fill_triangle` (per-pixel edge-distance ramp, like
            // `fill_disc`), not a column scan: its slanted edge needs sub-pixel coverage.
            fill_triangle(
                buffer,
                width,
                [
                    (center.0 - size * 0.32, center.1 - size * 0.5),
                    (center.0 - size * 0.32, center.1 + size * 0.5),
                    (center.0 + size * 0.52, center.1),
                ],
                foreground,
                MARK_OPACITY,
            );
        }
        BubbleMark::Pause => {
            // Two `fill_box` bars: width `(size * 0.16).max(1.0)`, height `size * 0.62`, gap
            // `size * 0.12`, centred so the gap straddles `center.0`; `MARK_OPACITY` coverage.
            let bar = (size * 0.16).max(1.0);
            let height = size * 0.62;
            let gap = size * 0.12;
            let left = center.0 - bar - gap / 2.0;

            for offset in [0.0, bar + gap] {
                fill_box(
                    buffer,
                    width,
                    RECT {
                        left: (left + offset).round() as i32,
                        top: (center.1 - height / 2.0).round() as i32,
                        right: (left + offset + bar).round() as i32,
                        bottom: (center.1 + height / 2.0).round() as i32,
                    },
                    foreground,
                    MARK_OPACITY,
                );
            }
        }
        BubbleMark::Page => {
            // Three lines: `line_height = max(size * 0.12, 1.0)`, `gap = max(size * 0.16, 1.0)`,
            // bottom line inset `size * 0.22` on the right; full coverage.
            let lines = 3;
            let line_height = (size * 0.12).max(1.0);
            let gap = (size * 0.16).max(1.0);
            let total = lines as f32 * line_height + (lines - 1) as f32 * gap;
            let mut top = center.1 - total / 2.0;
            for line in 0..lines {
                let inset = if line == lines - 1 { size * 0.22 } else { 0.0 };
                fill_box(
                    buffer,
                    width,
                    RECT {
                        left: (center.0 - size * 0.42) as i32,
                        top: top.round() as i32,
                        right: (center.0 + size * 0.42 - inset) as i32,
                        bottom: (top + line_height).round() as i32,
                    },
                    foreground,
                    1.0,
                );
                top += line_height + gap;
            }
        }
        BubbleMark::Picture => {
            // Accent dot: radius `(size * 0.26).max(2.0)`, per-pixel disc coverage (picture/other
            // kind whose own frame is not in hand).
            let dot = (size * 0.26).max(2.0);
            for y in 0..=(dot.ceil() as i32 * 2) {
                for x in 0..=(dot.ceil() as i32 * 2) {
                    let dx = x as f32 - dot;
                    let dy = y as f32 - dot;
                    let distance = (dx * dx + dy * dy).sqrt();
                    let coverage = (dot - distance + 0.5).clamp(0.0, 1.0);
                    put(
                        buffer,
                        width,
                        center.0 as i32 - dot as i32 + x,
                        center.1 as i32 - dot as i32 + y,
                        accent,
                        coverage,
                    );
                }
            }
        }
    }
}

/// Paint the failure mark for `MediaType::Unplayable`: full `palette.background` panel, then an
/// opaque `palette.foreground` cross (`draw_cross`, same shape as the caption close glyph) when
/// `min(width, height) >= 16`. No-op if side is 0 or `buffer` is shorter than `width*height*4`.
///
/// Built rather than decoded, and never cached (`src/ui/preview_window/pin_walk.rs::unplayable_media`):
/// there is no file image to show; the mark means "tried and failed", distinct from a kind with no
/// preview (`MediaType::Unplayable` in `src/ui/preview_window/media_types.rs`).
/// UNIT: panel is fully opaque premultiplied BGRA, so it is valid both as layered pixels and as a
/// straight preview frame (at alpha 255 premultiplied == straight; see `src/text/pin_chrome.rs`
/// module UNIT).
pub(crate) fn paint_failure_mark(
    buffer: &mut [u8],
    width: u32,
    height: u32,
    palette: &ChromePalette,
) {
    let side = width.min(height);
    if side == 0 || buffer.len() < width as usize * height as usize * 4 {
        return;
    }

    let (w, h) = (width as i32, height as i32);
    fill_box(
        buffer,
        w,
        RECT {
            left: 0,
            top: 0,
            right: w,
            bottom: h,
        },
        palette.background,
        1.0,
    );

    // Below 16 px the bare panel is the answer: a cross a few pixels wide reads as noise.
    if side < 16 {
        return;
    }

    let side = side as f32;
    let span = (side * 0.62).round() as i32;
    let stroke = (side * 0.085).round().max(2.0);
    draw_cross(
        buffer,
        w,
        w / 2,
        h / 2 - (stroke.round() as i32) / 2,
        span,
        stroke,
        palette.foreground,
    );
}
