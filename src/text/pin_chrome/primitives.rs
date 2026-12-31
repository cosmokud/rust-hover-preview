//! Shared drawing primitives for pinned-preview chrome: theme palette (`ChromePalette`),
//! premultiplied BGRA pixel writes (`put`), hand-drawn shapes (`fill_*`, `stroke_*`, `draw_*`),
//! and GDI text measurement (`measure_text`, `measure_run`, `TextMeasurer`, `DpiScale`).
//!
//! Shapes are shared so callers cannot drift: `draw_cross` is both the caption close mark and the
//! failure mark, and `round_rect_coverage` is the single geometry behind `fill_round_rect` and
//! `stroke_round_rect` (panel, outline, groove). UNIT: `RECT` bounds are left/top inclusive,
//! right/bottom exclusive; buffers are top-down BGRA premultiplied, row stride `width * 4` bytes.

use crate::text::text_paint::{self, DibSurface};
use crate::CONFIG;
use windows::core::PCWSTR;
use windows::Win32::Foundation::{RECT, SIZE};
use windows::Win32::Graphics::Gdi::{GetTextExtentExPointW, GetTextExtentPoint32W, SelectObject};

/// Theme inks for pinned-preview chrome (caption, bubble, info panel, menu, find bar, playlist,
/// transport, read-only pill). Built by `current` from the active `TextTheme` so chrome matches
/// the page: One Dark Pro, Atom One Light, or a user `.tmTheme` (`text_theme::loaded`).
pub(crate) struct ChromePalette {
    /// Theme `background`: caption bar, bubble face, panel pages.
    pub(crate) background: [u8; 3],
    /// Theme `foreground`: title text and glyph ink.
    pub(crate) foreground: [u8; 3],
    /// Theme `support.function` ink (cyan): bubble ring, played part of the transport bar,
    /// read-only pill, switched-on find-bar marks.
    pub(crate) accent: [u8; 3],
    /// Theme `entity.name.function` blue (`#61AFEF` One Dark Pro, `#4078F2` Atom One Light):
    /// the FPS figure written over its popup panel
    /// (`src/text/pin_chrome/transport.rs::paint_fps_popup_text`) and the info-panel caption ink
    /// on dark themes.
    ///
    /// Distinct from `accent` (theme `support.function` cyan: `#56B6C2` / `#0184BC`) because every
    /// bundled theme separates function-name blue from support cyan.
    pub(crate) blue: [u8; 3],
    /// Info-panel fact caption-name ink (`Kind`, `Size`, `Resolution`): `blue` on dark themes
    /// (`#61AFEF`), `accent` on light themes (`#0184BC`), so captions separate from `value` on
    /// both. Resolved against `background` by `info_caption_ink`.
    pub(crate) caption: [u8; 3],
    /// Theme `constant.numeric` ink run through `text_paint::readable` against `background` so it
    /// stays legible on both bundled themes: caption state buttons (`AlwaysOnTop` on, `Detach`
    /// spent, `FullMode` on; `src/text/pin_chrome/caption.rs::paint_button`), caption detail
    /// values, audio-card and playlist-row format facts
    /// (`src/text/audio_preview/page.rs::build_page`), transport read-outs.
    pub(crate) number: [u8; 3],
    /// Info-panel fact value ink (`Image`, `6.0 MB`, `1920 × 1080`): `number` on dark themes
    /// (`#D19A66`) and theme `variable` red-orange on light themes (`#E45649`), so values separate
    /// from `caption`. Resolved against `background` by `info_value_ink`.
    pub(crate) value: [u8; 3],
    /// True when `text_paint::luminance(background) <= 0.5`. Selects `caption`/`value` inks and
    /// the blend direction of `hover` (toward white on dark, black on light).
    pub(crate) dark: bool,
}

impl ChromePalette {
    /// Palette for `CONFIG.theme` via `text_theme::loaded`, or `None` if the config lock is
    /// poisoned or the theme cannot be loaded (bundled themes ship, so `None` means no chrome
    /// rather than guessed colors).
    pub(crate) fn current() -> Option<Self> {
        let kind = CONFIG.lock().ok()?.theme;
        let theme = crate::text::text_theme::loaded(kind)?;

        let background = text_paint::rgb(theme.background());
        let foreground = text_paint::rgb(theme.foreground());
        // Same theme scope (`support.function`) the audio card uses for its accent; that card runs
        // it through `text_paint::readable`, identical to `rgb` on both bundled themes
        // (`src/text/audio_preview/page.rs::build_page`).
        let accent = text_paint::rgb(theme.style_for_scopes(&["support.function"]).foreground);
        let blue = text_paint::rgb(theme.style_for_scopes(&["entity.name.function"]).foreground);
        // `constant.numeric` passed through `text_paint::readable` against `background`, the same
        // scope and call `audio_preview::build_page` uses for its card's `number`.
        let number = text_paint::readable(
            text_paint::rgb(theme.style_for_scopes(&["constant.numeric"]).foreground),
            background,
        );
        let dark = text_paint::luminance(background) <= 0.5;
        // Info-panel caption ink: function-name blue on dark, support cyan on light (`#0184BC`).
        let caption = if dark { blue } else { accent };
        // Info-panel value ink: numeric ink on dark, theme `variable` red-orange on light (`#E45649`).
        let value = if dark {
            number
        } else {
            text_paint::rgb(theme.style_for_scopes(&["variable"]).foreground)
        };

        Some(Self {
            background,
            foreground,
            accent,
            blue,
            caption,
            number,
            value,
            dark,
        })
    }

    /// Info-panel value ink: `value` passed through `text_paint::readable_contrast` against
    /// `INFO_PANEL_VALUE_CONTRAST`. Both bundled themes keep their own color (One Dark Pro
    /// `#D19A66`, Atom One Light `#E45649`); only faint custom themes are pulled toward black/white.
    pub(crate) fn info_value_ink(&self) -> [u8; 3] {
        text_paint::readable_contrast(self.value, self.background, INFO_PANEL_VALUE_CONTRAST)
    }

    /// Info-panel caption ink: `caption` passed through `text_paint::readable_contrast` against
    /// `INFO_PANEL_CAPTION_CONTRAST`. Both bundled themes keep their own color (One Dark Pro
    /// `#61AFEF`, Atom One Light `#0184BC`).
    pub(crate) fn info_caption_ink(&self) -> [u8; 3] {
        text_paint::readable_contrast(self.caption, self.background, INFO_PANEL_CAPTION_CONTRAST)
    }

    /// `background` blended toward white (dark themes) or black (light themes).
    /// UNIT: `amount` `0.0..=1.0`; `hover(0.0) == background`. Used for washes, hairlines and
    /// panel outlines.
    pub(crate) fn hover(&self, amount: f32) -> [u8; 3] {
        let toward = if self.dark {
            [255, 255, 255]
        } else {
            [0, 0, 0]
        };
        text_paint::blend(self.background, toward, amount)
    }

    /// Disabled / off-state ink: `foreground` blended toward `background` by `FADED_INK`.
    /// Used for caption buttons not offering their state (off `AlwaysOnTop`, normal `FullMode`,
    /// unoffered `Detach`; `src/text/pin_chrome/caption.rs::paint_button`) and disabled menu rows
    /// (`src/text/pin_chrome/menu.rs::MenuRow::disabled`). Blended rather than a fixed grey so it
    /// reads on both dark and light themes.
    pub(crate) fn faded(&self) -> [u8; 3] {
        text_paint::blend(self.foreground, self.background, FADED_INK)
    }

    /// Lit state ink: `ink` blended toward white by `LIT_INK` while hovered/pressed, keeping the
    /// state hue. Matches the audio card's lit window buttons (`blend(number, white, 0.35)`,
    /// `src/text/audio_preview/page.rs::paint`); caption caller `caption.rs::paint_button`.
    pub(crate) fn lit(&self, ink: [u8; 3]) -> [u8; 3] {
        text_paint::blend(ink, [255, 255, 255], LIT_INK)
    }
}

/// Blend amount `ChromePalette::faded` moves `foreground` toward `background` (`UNIT: 0..=1`).
/// Single constant for every faded ink (caption off/unoffered states, disabled menu rows) so all
/// faded marks match.
const FADED_INK: f32 = 0.45;

/// Minimum WCAG contrast ratio for info-panel caption ink against `background` (`UNIT: ratio`,
/// AA large-text floor 3.0). Bundled themes already clear it (`#61AFEF` on One Dark Pro 5.92:1,
/// `#0184BC` on Atom One Light 4.00:1); `readable_contrast` pulls fainter custom themes just past
/// the floor.
pub(crate) const INFO_PANEL_CAPTION_CONTRAST: f32 = 3.0;

/// Minimum WCAG contrast ratio for info-panel value ink against `background` (`UNIT: ratio`, AA
/// large-text floor 3.0). Bundled themes already clear it (`#D19A66` on One Dark Pro 5.68:1,
/// `#E45649` on Atom One Light 3.51:1).
pub(crate) const INFO_PANEL_VALUE_CONTRAST: f32 = 3.0;

/// Blend amount `ChromePalette::lit` moves state ink toward white while hovered/pressed
/// (`UNIT: 0..=1`; matches the audio card's lit window buttons).
const LIT_INK: f32 = 0.35;

/// Caption text face for the active locale: `lang::ui_face` returns the locale's CJK face
/// (`ja` Yu Gothic UI, `zh` Microsoft YaHei UI, `ko` Malgun Gothic) when installed, else Segoe UI.
fn caption_face() -> &'static str {
    crate::lang::ui_face()
}

/// Caption glyph stroke width. UNIT: logical px, scaled by display scale (min 1 physical px).
pub(super) const GLYPH_STROKE_PIXELS: f32 = 1.4;
/// Caption glyph square span. UNIT: logical px (`paint_glyph` scales it and floors at 6 px).
pub(super) const GLYPH_PIXELS: f32 = 10.0;

/// Raw pixel pointer of `surface` (`DibSurface::bits`), which every box, disc and glyph here is
/// drawn into.
///
/// # Safety
///
/// `surface` must not be drawn into by GDI and no other slice or borrow of its pixels may be live
/// while the caller's slice built from the returned pointer lives; the slice must end before GDI
/// touches the surface again. Returns `*mut u8` rather than a slice so the caller scopes the
/// borrow; `&DibSurface` is shared because pixel writes are the only mutation.
/// UNIT: top-down BGRA premultiplied, `surface.width * surface.height * 4` bytes, row stride
/// `surface.width * 4`.
pub(crate) unsafe fn surface_pixels(surface: &DibSurface) -> *mut u8 {
    surface.bits()
}

/// Source-over composite of `color` at `coverage` onto one pixel at `(x, y)`.
/// UNIT: `coverage` 0..=1 alpha; buffer is top-down BGRA premultiplied with `width` pixels/row
/// (`color` is RGB: `color[2]` -> blue byte 0, `color[0]` -> red byte 2); out-of-range x/y and
/// truncated buffers are ignored.
pub(super) fn put(buffer: &mut [u8], width: i32, x: i32, y: i32, color: [u8; 3], coverage: f32) {
    if x < 0 || y < 0 || x >= width {
        return;
    }

    let index = (y as usize * width as usize + x as usize) * 4;
    if index + 3 >= buffer.len() {
        return;
    }

    let alpha = (coverage.clamp(0.0, 1.0) * 255.0).round() as u32;
    if alpha == 0 {
        return;
    }

    let existing = [
        buffer[index],
        buffer[index + 1],
        buffer[index + 2],
        buffer[index + 3],
    ];
    let existing_alpha = existing[3] as u32;
    let inverse = 255 - alpha;

    // Existing pixel is premultiplied too: out = color * alpha + existing * (1 - alpha), +127
    // for rounding the /255.
    buffer[index] = (((color[2] as u32 * alpha) + existing[0] as u32 * inverse + 127) / 255) as u8;
    buffer[index + 1] =
        (((color[1] as u32 * alpha) + existing[1] as u32 * inverse + 127) / 255) as u8;
    buffer[index + 2] =
        (((color[0] as u32 * alpha) + existing[2] as u32 * inverse + 127) / 255) as u8;
    buffer[index + 3] = (alpha + (existing_alpha * inverse + 127) / 255).min(255) as u8;
}

pub(super) fn fill_box(buffer: &mut [u8], width: i32, rect: RECT, color: [u8; 3], coverage: f32) {
    for y in rect.top..rect.bottom {
        for x in rect.left..rect.right {
            put(buffer, width, x, y, color, coverage);
        }
    }
}

/// Box outline drawn inside `rect` (thickness rounded to whole px, min 1) so a glyph stays the
/// size it was asked for rather than a stroke wider on each side.
pub(super) fn stroke_box(
    buffer: &mut [u8],
    width: i32,
    rect: RECT,
    thickness: f32,
    color: [u8; 3],
    coverage: f32,
) {
    let thickness = thickness.round().max(1.0) as i32;
    let (left, top, right, bottom) = (rect.left, rect.top, rect.right, rect.bottom);

    fill_box(
        buffer,
        width,
        RECT {
            left,
            top,
            right,
            bottom: (top + thickness).min(bottom),
        },
        color,
        coverage,
    );
    fill_box(
        buffer,
        width,
        RECT {
            left,
            top: (bottom - thickness).max(top),
            right,
            bottom,
        },
        color,
        coverage,
    );
    fill_box(
        buffer,
        width,
        RECT {
            left,
            top,
            right: (left + thickness).min(right),
            bottom,
        },
        color,
        coverage,
    );
    fill_box(
        buffer,
        width,
        RECT {
            left: (right - thickness).max(left),
            top,
            right,
            bottom,
        },
        color,
        coverage,
    );
}

/// Fill a rounded rectangle with a vertical gradient: `blend(top, bottom, (y - rect.top) / height)`
/// per row, `round_rect_coverage` corners. Popups use the gradient (volume/FPS panels); passing the
/// same color twice gives a flat fill.
pub(super) fn fill_round_rect(
    buffer: &mut [u8],
    width: i32,
    rect: RECT,
    radius: f32,
    top: [u8; 3],
    bottom: [u8; 3],
    coverage: f32,
) {
    if rect.right <= rect.left || rect.bottom <= rect.top {
        return;
    }

    let height = (rect.bottom - rect.top) as f32;
    for y in rect.top..rect.bottom {
        let color = text_paint::blend(top, bottom, (y - rect.top) as f32 / height);
        for x in rect.left..rect.right {
            let coverage = coverage * round_rect_coverage(x, y, rect, radius);
            if coverage > 0.0 {
                put(buffer, width, x, y, color, coverage);
            }
        }
    }
}

/// Rounded-rect outline drawn inside `rect` (thickness rounded to whole px, min 1): coverage is
/// `round_rect_coverage(outer) - round_rect_coverage(inner)`. No-op if `rect` is thinner than
/// `2 * thickness`.
pub(super) fn stroke_round_rect(
    buffer: &mut [u8],
    width: i32,
    rect: RECT,
    radius: f32,
    thickness: f32,
    color: [u8; 3],
    coverage: f32,
) {
    let thickness = thickness.round().max(1.0) as i32;
    let inner = RECT {
        left: rect.left + thickness,
        top: rect.top + thickness,
        right: rect.right - thickness,
        bottom: rect.bottom - thickness,
    };
    if inner.right <= inner.left || inner.bottom <= inner.top {
        return;
    }

    let inner_radius = (radius - thickness as f32).max(0.0);
    for y in rect.top..rect.bottom {
        for x in rect.left..rect.right {
            let outline = (round_rect_coverage(x, y, rect, radius)
                - round_rect_coverage(x, y, inner, inner_radius))
            .max(0.0);
            if outline > 0.0 {
                put(buffer, width, x, y, color, coverage * outline);
            }
        }
    }
}

/// Coverage 0..=1 of pixel `(x, y)` by a rounded rectangle, from the signed distance to its edge
/// (`radius` clamped to half the smaller side). Single geometry behind `fill_round_rect` and
/// `stroke_round_rect` so a panel, its outline and its groove share corners.
/// UNIT: samples pixel centre `+0.5`, 1 px anti-alias ramp.
fn round_rect_coverage(x: i32, y: i32, rect: RECT, radius: f32) -> f32 {
    let half_width = (rect.right - rect.left) as f32 / 2.0;
    let half_height = (rect.bottom - rect.top) as f32 / 2.0;
    if half_width <= 0.0 || half_height <= 0.0 {
        return 0.0;
    }

    let radius = radius.clamp(0.0, half_width.min(half_height));
    let center_x = rect.left as f32 + half_width;
    let center_y = rect.top as f32 + half_height;
    let dx = ((x as f32 + 0.5 - center_x).abs() - (half_width - radius)).max(0.0);
    let dy = ((y as f32 + 0.5 - center_y).abs() - (half_height - radius)).max(0.0);
    let distance = (dx * dx + dy * dy).sqrt() - radius;

    (0.5 - distance).clamp(0.0, 1.0)
}

/// Fill a circle centred on `(center_x, center_y)` with a 1 px edge ramp (`radius` floored at 0.5).
/// Used for the volume popup knob + collar
/// (`src/text/pin_chrome/transport.rs::paint_volume_popup`), the FPS popup knob
/// (`src/text/pin_chrome/transport.rs::paint_fps_popup`), the audio card's beat dot
/// (`src/text/audio_preview/page.rs::paint`), and the bubble's scrim disc behind a mark
/// (`src/text/pin_chrome/bubble.rs::paint_bubble`).
pub(crate) fn fill_disc(
    buffer: &mut [u8],
    width: i32,
    center_x: f32,
    center_y: f32,
    radius: f32,
    color: [u8; 3],
    coverage: f32,
) {
    let radius = radius.max(0.5);
    let left = (center_x - radius - 1.0).floor() as i32;
    let right = (center_x + radius + 1.0).ceil() as i32;
    let top = (center_y - radius - 1.0).floor() as i32;
    let bottom = (center_y + radius + 1.0).ceil() as i32;

    for y in top..=bottom {
        for x in left..=right {
            let dx = x as f32 + 0.5 - center_x;
            let dy = y as f32 + 0.5 - center_y;
            let edge = (radius - (dx * dx + dy * dy).sqrt() + 0.5).clamp(0.0, 1.0);
            if edge > 0.0 {
                put(buffer, width, x, y, color, coverage * edge);
            }
        }
    }
}

/// Fill a ring centred on `(center_x, center_y)` at `radius`, `thickness` wide (outer
/// `radius + thickness/2`, inner `max(radius - thickness/2, 0)`). Used for the audio card's beat
/// ripples (`src/text/audio_preview/page.rs::paint`) and the playlist search mark's lens
/// (`src/text/pin_chrome/playlist.rs::paint_search_mark`).
#[allow(clippy::too_many_arguments)]
pub(crate) fn fill_ring(
    buffer: &mut [u8],
    width: i32,
    center_x: f32,
    center_y: f32,
    radius: f32,
    thickness: f32,
    color: [u8; 3],
    coverage: f32,
) {
    let outer = radius + thickness / 2.0;
    let inner = (radius - thickness / 2.0).max(0.0);
    let left = (center_x - outer - 1.0).floor() as i32;
    let right = (center_x + outer + 1.0).ceil() as i32;
    let top = (center_y - outer - 1.0).floor() as i32;
    let bottom = (center_y + outer + 1.0).ceil() as i32;

    for y in top..=bottom {
        for x in left..=right {
            let dx = x as f32 + 0.5 - center_x;
            let dy = y as f32 + 0.5 - center_y;
            let distance = (dx * dx + dy * dy).sqrt();
            // Outer edge ramp minus inner hole ramp, each the `fill_disc`-style 1 px ramp.
            let edge =
                (outer - distance + 0.5).clamp(0.0, 1.0) - (inner - distance + 0.5).clamp(0.0, 1.0);
            if edge > 0.0 {
                put(buffer, width, x, y, color, coverage * edge);
            }
        }
    }
}

/// Fill a triangle by half-plane distance: per pixel, `max(edge)` gives the signed distance to the
/// nearest edge and coverage is `(0.5 - distance).clamp(0, 1)`, the same 1 px ramp `fill_disc`
/// uses. Edges orient outward from the opposite corner, so winding order does not matter, and
/// there is no scanline: slanted edges get sub-pixel coverage instead of column stair-steps.
///
/// Callers (every purely sloped chrome mark): transport play glyph
/// (`src/text/pin_chrome/transport.rs::draw_play_glyph`), transport step triangles
/// (`src/text/pin_chrome/transport.rs::draw_track_step`), bubble play mark
/// (`src/text/pin_chrome/bubble.rs::paint_mark`).
pub(super) fn fill_triangle(
    buffer: &mut [u8],
    width: i32,
    corners: [(f32, f32); 3],
    color: [u8; 3],
    coverage: f32,
) {
    // Each edge as `(nx, ny, at)`: unit outward normal and `at = -(n . from)`, so
    // `nx*x + ny*y + at` is the signed distance. Outward is away from the opposite corner, so the
    // winding order of `corners` does not matter.
    let mut edges = [(0.0f32, 0.0f32, 0.0f32); 3];
    for index in 0..3 {
        let from = corners[index];
        let to = corners[(index + 1) % 3];
        let (dx, dy) = (to.0 - from.0, to.1 - from.1);
        let length = (dx * dx + dy * dy).sqrt().max(f32::EPSILON);
        let (nx, ny) = (dy / length, -dx / length);
        let opposite = corners[(index + 2) % 3];
        let outward = if nx * (opposite.0 - from.0) + ny * (opposite.1 - from.1) > 0.0 {
            -1.0
        } else {
            1.0
        };
        let (nx, ny) = (nx * outward, ny * outward);
        edges[index] = (nx, ny, -(nx * from.0 + ny * from.1));
    }

    let mut left = f32::INFINITY;
    let mut right = f32::NEG_INFINITY;
    let mut top = f32::INFINITY;
    let mut bottom = f32::NEG_INFINITY;
    for corner in corners {
        left = left.min(corner.0);
        right = right.max(corner.0);
        top = top.min(corner.1);
        bottom = bottom.max(corner.1);
    }
    // One pixel beyond the corner bounds on every side (floor/ceil), so edge-clipped pixels are
    // still sampled.
    let (left, right) = ((left - 1.0).floor() as i32, (right + 1.0).ceil() as i32);
    let (top, bottom) = ((top - 1.0).floor() as i32, (bottom + 1.0).ceil() as i32);

    for y in top..=bottom {
        for x in left..=right {
            let (point_x, point_y) = (x as f32 + 0.5, y as f32 + 0.5);
            let outside = edges
                .iter()
                .map(|&(nx, ny, at)| nx * point_x + ny * point_y + at)
                .fold(f32::NEG_INFINITY, f32::max);
            let edge = (0.5 - outside).clamp(0.0, 1.0);
            if edge > 0.0 {
                put(buffer, width, x, y, color, coverage * edge);
            }
        }
    }
}

/// Fill a polygon (`>= 3` points) by 4x4 supersampling (`SAMPLES = 4`): coverage = inside samples
/// / 16 (`point_in_polygon` even-odd rule). Cheaper than a scanline for the small marks drawn here:
/// menu submenu arrow (`src/text/pin_chrome/menu.rs::paint_menu_popup_at`) and transport speaker
/// body (`src/text/pin_chrome/transport.rs::paint_speaker`).
pub(super) fn fill_polygon(
    buffer: &mut [u8],
    width: i32,
    points: &[(f32, f32)],
    color: [u8; 3],
    coverage: f32,
) {
    const SAMPLES: i32 = 4;

    if points.len() < 3 {
        return;
    }

    let left = points
        .iter()
        .map(|p| p.0)
        .fold(f32::INFINITY, f32::min)
        .floor() as i32;
    let right = points
        .iter()
        .map(|p| p.0)
        .fold(f32::NEG_INFINITY, f32::max)
        .ceil() as i32;
    let top = points
        .iter()
        .map(|p| p.1)
        .fold(f32::INFINITY, f32::min)
        .floor() as i32;
    let bottom = points
        .iter()
        .map(|p| p.1)
        .fold(f32::NEG_INFINITY, f32::max)
        .ceil() as i32;

    for y in top..=bottom {
        for x in left..=right {
            let mut inside = 0;
            for sample_y in 0..SAMPLES {
                for sample_x in 0..SAMPLES {
                    let point = (
                        x as f32 + (sample_x as f32 + 0.5) / SAMPLES as f32,
                        y as f32 + (sample_y as f32 + 0.5) / SAMPLES as f32,
                    );
                    if point_in_polygon(point, points) {
                        inside += 1;
                    }
                }
            }

            if inside > 0 {
                let edge = inside as f32 / (SAMPLES * SAMPLES) as f32;
                put(buffer, width, x, y, color, coverage * edge);
            }
        }
    }
}

fn point_in_polygon(point: (f32, f32), points: &[(f32, f32)]) -> bool {
    let mut inside = false;
    let mut previous = points.len() - 1;

    for current in 0..points.len() {
        let (x, y) = points[current];
        let (previous_x, previous_y) = points[previous];

        if (y > point.1) != (previous_y > point.1)
            && point.0 < (previous_x - x) * (point.1 - y) / (previous_y - y) + x
        {
            inside = !inside;
        }

        previous = current;
    }

    inside
}

/// Upper half of a ring: the shackle of the read-only pill's padlock
/// (`src/text/pin_chrome/page_marks.rs::paint_read_only_pill`).
/// Same radial band as `fill_ring`, drawn only above `center.1`, with a `half`-px vertical fade
/// at the open ends (`end = (-dy / half).clamp(0, 1)`).
pub(super) fn stroke_top_arc(
    buffer: &mut [u8],
    width: i32,
    center: (f32, f32),
    radius: f32,
    thickness: f32,
    color: [u8; 3],
    coverage: f32,
) {
    let half = (thickness / 2.0).max(0.5);
    let reach = radius + half + 1.0;
    let left = (center.0 - reach).floor() as i32;
    let right = (center.0 + reach).ceil() as i32;
    let top = (center.1 - reach).floor() as i32;
    let bottom = center.1.floor() as i32;

    for y in top..=bottom {
        for x in left..=right {
            let dx = x as f32 + 0.5 - center.0;
            let dy = y as f32 + 0.5 - center.1;
            let distance = (dx * dx + dy * dy).sqrt();
            let radial = (half + 0.5 - (distance - radius).abs()).clamp(0.0, 1.0);
            if radial <= 0.0 {
                continue;
            }

            // Fade the open ends over the `half` px above the centre line (`end` 0 at the line,
            // 1 at `-half`).
            let end = (-dy / half).clamp(0.0, 1.0);
            if end > 0.0 {
                put(buffer, width, x, y, color, coverage * radial * end);
            }
        }
    }
}

/// Ring band of `radius`/`thickness` limited to angles within `SPREAD` rad of +x (mirrored in
/// `|dy|`), with a `feather`-rad angular fade: the sound arcs of the transport volume speaker
/// (`src/text/pin_chrome/transport.rs::paint_speaker`).
pub(super) fn stroke_arc(
    buffer: &mut [u8],
    width: i32,
    center: (f32, f32),
    radius: f32,
    thickness: f32,
    color: [u8; 3],
    coverage: f32,
) {
    let half = (thickness / 2.0).max(0.5);
    let reach = radius + half + 1.0;
    let left = (center.0 - reach).floor() as i32;
    let right = (center.0 + reach).ceil() as i32;
    let top = (center.1 - reach).floor() as i32;
    let bottom = (center.1 + reach).ceil() as i32;

    // Angular half-width `SPREAD` rad around +x, faded over the outer `feather` rad so the end is
    // soft rather than a stair step.
    const SPREAD: f32 = 0.85;
    let feather = 0.14;

    for y in top..=bottom {
        for x in left..=right {
            let dx = x as f32 + 0.5 - center.0;
            let dy = y as f32 + 0.5 - center.1;
            let distance = (dx * dx + dy * dy).sqrt();
            let radial = (half + 0.5 - (distance - radius).abs()).clamp(0.0, 1.0);
            if radial <= 0.0 {
                continue;
            }

            let angle = dy.abs().atan2(dx);
            let spread = ((SPREAD - angle) / feather).clamp(0.0, 1.0);
            if spread > 0.0 {
                put(buffer, width, x, y, color, coverage * radial * spread);
            }
        }
    }
}

/// Round-capped line from `from` to `to`: pixels within `max(thickness/2, 0.5)` of the segment,
/// with a 1 px edge ramp (`(half + 0.5 - distance).clamp(0, 1)`).
/// XREF: `src/text/audio_preview/page.rs::paint_window_button` (Minimize dash, Close cross,
/// AlwaysOnTop head arms) and the caption's chevrons/cross.
pub(crate) fn stroke_segment(
    buffer: &mut [u8],
    width: i32,
    from: (f32, f32),
    to: (f32, f32),
    thickness: f32,
    color: [u8; 3],
    coverage: f32,
) {
    let half = (thickness / 2.0).max(0.5);
    let left = (from.0.min(to.0) - half - 1.0).floor() as i32;
    let right = (from.0.max(to.0) + half + 1.0).ceil() as i32;
    let top = (from.1.min(to.1) - half - 1.0).floor() as i32;
    let bottom = (from.1.max(to.1) + half + 1.0).ceil() as i32;

    for y in top..=bottom {
        for x in left..=right {
            let distance = distance_to_segment((x as f32 + 0.5, y as f32 + 0.5), from, to);
            let edge = (half + 0.5 - distance).clamp(0.0, 1.0);
            if edge > 0.0 {
                put(buffer, width, x, y, color, coverage * edge);
            }
        }
    }
}

fn distance_to_segment(point: (f32, f32), from: (f32, f32), to: (f32, f32)) -> f32 {
    let (dx, dy) = (to.0 - from.0, to.1 - from.1);
    let length_squared = dx * dx + dy * dy;
    let along = if length_squared <= f32::EPSILON {
        0.0
    } else {
        (((point.0 - from.0) * dx + (point.1 - from.1) * dy) / length_squared).clamp(0.0, 1.0)
    };

    let nearest = (from.0 + along * dx, from.1 + along * dy);
    ((point.0 - nearest.0).powi(2) + (point.1 - nearest.1).powi(2)).sqrt()
}

/// Round-capped/joined polyline stroked as the union of its capsule segments: per pixel, the
/// minimum distance over all `points.windows(2)` gives one coverage ramp, so overlapping round
/// joins do not double-blend. Single-point input draws a disc.
/// CONTRACT: sampling clips to `clip` (`left..right`, `top..bottom` half-open); empty `points` draws
/// nothing.
/// XREF: `src/text/pin_chrome/lucide.rs::draw` (caption `FullMode`/`OpenWith` icons).
pub(super) fn stroke_polyline(
    buffer: &mut [u8],
    width: i32,
    points: &[(f32, f32)],
    thickness: f32,
    color: [u8; 3],
    coverage: f32,
    clip: RECT,
) {
    let Some(&first) = points.first() else {
        return;
    };
    let half = (thickness / 2.0).max(0.5);

    let (mut min_x, mut max_x) = (first.0, first.0);
    let (mut min_y, mut max_y) = (first.1, first.1);
    for &(x, y) in points {
        min_x = min_x.min(x);
        max_x = max_x.max(x);
        min_y = min_y.min(y);
        max_y = max_y.max(y);
    }
    let left = ((min_x - half - 1.0).floor() as i32).max(clip.left);
    let right = ((max_x + half + 1.0).ceil() as i32).min(clip.right - 1);
    let top = ((min_y - half - 1.0).floor() as i32).max(clip.top);
    let bottom = ((max_y + half + 1.0).ceil() as i32).min(clip.bottom - 1);
    if left > right || top > bottom {
        return;
    }

    for y in top..=bottom {
        for x in left..=right {
            let point = (x as f32 + 0.5, y as f32 + 0.5);
            let distance = if points.len() == 1 {
                ((point.0 - first.0).powi(2) + (point.1 - first.1).powi(2)).sqrt()
            } else {
                points
                    .windows(2)
                    .map(|pair| distance_to_segment(point, pair[0], pair[1]))
                    .fold(f32::INFINITY, f32::min)
            };
            let edge = (half + 0.5 - distance).clamp(0.0, 1.0);
            if edge > 0.0 {
                put(buffer, width, x, y, color, coverage * edge);
            }
        }
    }
}

/// Cross of two diagonals, each a `stroke_segment` (anti-aliased distance ramp), centred on
/// `(center_x, center_y)` over `span` pixels. Used for the caption Close glyph
/// (`src/text/pin_chrome/caption.rs::paint_glyph`), the find bar's close button, the playlist
/// search field's clear button, and `src/text/pin_chrome/bubble.rs::paint_failure_mark`.
///
/// WHY strokes rather than a column walk: a column walk gives every column a whole number of rows,
/// which turns a 10 px diagonal into stair-steps. Same distance ramp as `stroke_polyline` (the
/// lucide hand-off mark on the same strip); `stroke_box`/`fill_box` marks stay hard-edged.
pub(super) fn draw_cross(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    span: i32,
    thickness: f32,
    color: [u8; 3],
) {
    // A 45-degree diagonal with vertical column height `thickness` has perpendicular width
    // `thickness / sqrt(2)` (`FRAC_1_SQRT_2`), so the mark keeps the walked width while gaining
    // anti-aliased edges.
    let edge = (thickness * std::f32::consts::FRAC_1_SQRT_2).max(1.0);
    let half = span as f32 / 2.0;

    // Endpoints at the centres of opposite corner pixels, matching the span the walk covered.
    let (middle_x, middle_y) = (center_x as f32 + 0.5, center_y as f32 + 0.5);
    for down in [1.0, -1.0] {
        stroke_segment(
            buffer,
            width,
            (middle_x - half, middle_y - half * down),
            (middle_x + half, middle_y + half * down),
            edge,
            color,
            1.0,
        );
    }
}

/// One chevron pointing left or right (caption `Previous`/`Next`), two `stroke_segment` arms
/// meeting on the column the mark points at: vertex at `center_x +/- span/2`, arms opening to
/// `center_y +/- span/2` (glyph-square height `span + 1`).
///
/// WHY a chevron and not an arrowhead: Previous/Next walk a folder with no end, so the mark says
/// direction only. WHY two strokes: a column walk stair-steps a slanted edge. Each arm stops
/// `edge/2` short of the vertex (where the round cap of the ramp reaches), so a chevron whose arms
/// met would exceed the glyph square by one pixel each way at 200%
/// (`src/text/pin_chrome/tests/caption.rs::draws_the_caption_glyphs`).
#[allow(clippy::too_many_arguments)] // Which way it points is a fact about the mark, not a drawing flag.
pub(super) fn draw_chevron(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    span: i32,
    thickness: f32,
    color: [u8; 3],
    pointing_right: bool,
) {
    // Same `1 / sqrt(2)` conversion as `draw_cross`: the arm is shallower than 45 degrees, so
    // matching its column rows exactly would need a stroke wider than `thickness * FRAC_1_SQRT_2`;
    // the wider stroke's round ends spill a row outside the glyph square at 200%, so the narrower
    // width is used.
    let edge = (thickness * std::f32::consts::FRAC_1_SQRT_2).max(1.0);
    let half = span as f32 / 2.0;
    let (middle_x, middle_y) = (center_x as f32 + 0.5, center_y as f32 + 0.5);
    let point = if pointing_right { half } else { -half };

    // Stop `edge / 2` short of the vertex: the round cap then reaches into the pointed-to column
    // without spilling past it.
    let stop = edge / 2.0;
    for down in [-1.0, 1.0] {
        // Far end at the middle of the outer end pixel, vertex at the middle of the pointed-to
        // column, matching the span the column walk covered.
        let far = (middle_x - point, middle_y + down * half);
        let vertex = (middle_x + point, middle_y);
        let (dx, dy) = (vertex.0 - far.0, vertex.1 - far.1);
        let length = (dx * dx + dy * dy).sqrt().max(f32::EPSILON);

        stroke_segment(
            buffer,
            width,
            far,
            (vertex.0 - dx / length * stop, vertex.1 - dy / length * stop),
            edge,
            color,
            1.0,
        );
    }
}

/// Always-on-top mark: ceiling bar plus upward arrow (`CaptionButton::AlwaysOnTop`).
///
/// Drawn to the caption glyph square: ceiling on the square's top `thick` rows, stem ending on the
/// square's bottom row (height matches the maximize box / close cross at every scale; tested by
/// `draws_the_caption_glyphs` in `src/text/pin_chrome/tests/caption.rs`). Bar and stem are
/// whole-pixel `fill_box` runs, not strokes, so they do not bleed half a ramp past the square's
/// boundary; only the head arms are `stroke_segment`.
pub(crate) fn draw_pin_top(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    span: i32,
    thickness: f32,
    color: [u8; 3],
) {
    let edge = thickness.round().max(1.0);
    let thick = edge as i32;
    let half = (span / 2).max(1);
    let square = RECT {
        left: center_x - half,
        top: center_y - half,
        right: center_x + half + 1,
        bottom: center_y + half + 1,
    };

    // The ceiling: the square's top `thick` rows, full square width.
    fill_box(
        buffer,
        width,
        RECT {
            left: square.left,
            top: square.top,
            right: square.right,
            bottom: (square.top + thick).min(square.bottom),
        },
        color,
        1.0,
    );

    // Stem from below the ceiling to the square's bottom row, `thick` wide.
    let stem_left = center_x - thick / 2;
    fill_box(
        buffer,
        width,
        RECT {
            left: stem_left.max(square.left),
            top: (square.top + thick + 1).min(square.bottom),
            right: (stem_left + thick).min(square.right),
            bottom: square.bottom,
        },
        color,
        1.0,
    );

    // Head: two `stroke_segment` arms from the stem's top (`square.top + thick + 1`) out to
    // `arm = (half - thick - 1).max(1)` at `middle_y`.
    let (middle_x, middle_y) = (center_x as f32 + 0.5, center_y as f32 + 0.5);
    let tip = (middle_x, (square.top + thick + 1) as f32 + 0.5);
    let arm = (half - thick - 1).max(1) as f32;
    for side in [-1.0, 1.0] {
        stroke_segment(
            buffer,
            width,
            tip,
            (middle_x + side * arm, middle_y),
            edge,
            color,
            1.0,
        );
    }
}

/// Open-with-list mark: three list rows above a downward chevron (`CaptionButton::OpenWithList`,
/// opens the Shell's Open with dialog; `src/text/pin_chrome/caption.rs`).
///
/// WHY distinct from the `OpenWith` lucide external-link mark beside it: `OpenWith` opens the
/// default handler (a "going", arrow leaving a box); this opens the chooser (a "choosing", the
/// list itself). Two boxes with arrows would read as duplicate targets.
/// Rows are three equal `span + 1`-px lines (a bullet would be an unreadable speck at 10 px),
/// walked in whole pixels; the chevron is two `stroke_segment` arms like `draw_chevron`.
pub(super) fn draw_open_with_list(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    span: i32,
    thickness: f32,
    color: [u8; 3],
) {
    let edge = thickness.round().max(1.0);

    // Three rows at `center_y - half + {0, half/2, half}`, each `span + 1` px wide (whole-pixel
    // `put`; a shorter row would read as a bullet/dot at this size).
    let half = span / 2;
    for offset in [0, half / 2, half] {
        for x in (center_x - half)..=(center_x + half) {
            put(buffer, width, x, center_y - half + offset, color, 1.0);
        }
    }

    // Downward chevron: shoulders at `center_y + 0.35 * half`, horizontal reach `+/- 0.8 * half`,
    // tip on the square's bottom row (`center_y + half + 0.5`). Filling the lower square keeps the
    // mark vertically centred beside the other caption glyphs.
    let shoulder = half as f32 * 0.8;
    let top = center_y as f32 + half as f32 * 0.35;
    let (left, right) = (
        (center_x as f32 - shoulder, top),
        (center_x as f32 + shoulder, top),
    );
    let tip = (center_x as f32 + 0.5, center_y as f32 + half as f32 + 0.5);
    stroke_segment(buffer, width, left, tip, edge, color, 1.0);
    stroke_segment(buffer, width, right, tip, edge, color, 1.0);
}

/// Detach mark: two windows, one stepped out behind the other (`CaptionButton::Detach`;
/// `src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`).
///
/// The only caption mark about the window rather than the file: `OpenWith`/`OpenWithList` hand the
/// file to another program, while `Detach` hands this window to a process of its own. Sits between
/// the pin's buttons and the window controls (`Minimize`/`Maximize`/`Close`).
///
/// Back window is only its top and right edges (the ones not covered by the front window): a full
/// second outline would read as one thicker square, not two windows. Laid down in whole-pixel
/// `fill_box` runs for sharpness at every scale; a stroke would add an anti-aliased fringe.
pub(super) fn draw_detached_window(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    span: i32,
    thickness: f32,
    color: [u8; 3],
) {
    let thick = thickness.round().max(1.0) as i32;
    let half = (span / 2).max(1);
    // Back-window offset: a quarter of the span, min 2, capped at `half` so the front window keeps
    // positive size.
    let step = (span / 4).max(2).min(half);

    let left = center_x - half;
    let top = center_y - half;
    let right = center_x + half + 1;
    let bottom = center_y + half + 1;

    // The window in front: the whole outline, stepped down and left of the one behind it.
    stroke_box(
        buffer,
        width,
        RECT {
            left,
            top: top + step,
            right: right - step,
            bottom,
        },
        thick as f32,
        color,
        1.0,
    );

    // The window behind: its top edge, across the whole square, and its right edge down to where
    // the window in front takes the corner.
    fill_box(
        buffer,
        width,
        RECT {
            left: left + step,
            top,
            right,
            bottom: (top + thick).min(bottom),
        },
        color,
        1.0,
    );
    fill_box(
        buffer,
        width,
        RECT {
            left: (right - thick).max(left),
            top: top + thick,
            right,
            bottom: bottom - step,
        },
        color,
        1.0,
    );
}

/// Caption text style: body level (`text_paint::BODY_LEVEL`), no background/decorations, face
/// `caption_face()`; only the foreground color varies.
pub(super) fn caption_style(foreground: [u8; 3]) -> text_paint::TextStyle {
    text_paint::TextStyle {
        foreground,
        background: None,
        bold: false,
        italic: false,
        underline: false,
        strike: false,
        level: text_paint::BODY_LEVEL,
        face: caption_face(),
    }
}

/// Draw one transport clock (position or duration) via `clock_text`: `None` prints `--:--`.
/// `align_right` places the run at `rect.right - measured - 1` (both callers pass `true`); otherwise
/// `rect.left + 1`. GOTCHA: vertical centring uses `surface.height`, not `rect`.
/// XREF: `src/text/pin_chrome/transport.rs::paint_transport`.
pub(super) fn paint_time(
    surface: &DibSurface,
    palette: &ChromePalette,
    seconds: Option<f64>,
    rect: RECT,
    scale: f32,
    align_right: bool,
) {
    let text = clock_text(seconds);
    let style = caption_style(palette.foreground);

    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    let top = ((surface.height as i32 - cell) / 2).max(0);
    let left = if align_right {
        let measured = measure_text(surface, &style, &text, scale);
        (rect.right - measured - 1).max(rect.left)
    } else {
        rect.left + 1
    };

    let mut painter = text_paint::RunPainter::new(surface, scale);
    painter.draw(
        &text,
        left,
        RECT {
            left: rect.left,
            top,
            right: rect.right,
            bottom: (top + cell).min(surface.height as i32),
        },
        &style,
        palette.foreground,
        palette.background,
    );
}

/// Prefix widths of `text` at `style`/`scale` via one `GetTextExtentExPointW` call:
/// `columns[0] == 0`, `columns[k]` is the width through character `k`, last is the whole run.
/// CONTRACT: on success `len == text.chars().count() + 1`; empty text or GDI failure returns
/// `vec![0]` (length 1, not char_count + 1).
/// `GetTextExtentExPointW` reports per UTF-16 code unit; supplementary chars (2 units) are folded
/// into the one column their char ends at, so column indices count chars, not code units.
/// WHY one call: find bar measures the query on every caret blink/drag step
/// (`src/text/pin_chrome/find_bar.rs`); per-prefix `measure_text` calls would repeat font selection
/// for each prefix.
pub(super) fn measure_run(
    surface: &DibSurface,
    style: &text_paint::TextStyle,
    text: &str,
    scale: f32,
) -> Vec<i32> {
    let mut columns = vec![0];
    if text.is_empty() {
        return columns;
    }

    unsafe {
        let font = text_paint::create_font(
            text_paint::scaled(text_paint::LEVEL_FONT_PIXELS[style.level as usize], scale),
            style,
        );
        if font.0.is_null() {
            return columns;
        }

        let previous = SelectObject(surface.dc, font);
        let wide: Vec<u16> = text.encode_utf16().collect();
        let mut partial = vec![0i32; wide.len()];
        let mut extent = SIZE::default();
        let measured = GetTextExtentExPointW(
            surface.dc,
            PCWSTR(wide.as_ptr()),
            wide.len() as i32,
            i32::MAX,
            None,
            Some(partial.as_mut_ptr()),
            &mut extent,
        )
        .as_bool();
        let _ = SelectObject(surface.dc, previous);
        let _ = windows::Win32::Graphics::Gdi::DeleteObject(font);

        if !measured {
            return columns;
        }

        let mut units = 0usize;
        for character in text.chars() {
            units += character.len_utf16();
            columns.push(partial[units - 1]);
        }
    }

    columns
}

/// Format a transport clock from `seconds`: rounded to whole seconds, `M:SS`, or `H:MM:SS` when
/// hours > 0. CONTRACT: `None`, non-finite or negative -> `"--:--"`.
pub(crate) fn clock_text(seconds: Option<f64>) -> String {
    let Some(seconds) = seconds.filter(|value| value.is_finite() && *value >= 0.0) else {
        return "--:--".to_string();
    };

    let total = seconds.round() as u64;
    let (hours, minutes, seconds) = (total / 3600, (total % 3600) / 60, total % 60);

    if hours > 0 {
        format!("{hours}:{minutes:02}:{seconds:02}")
    } else {
        format!("{minutes}:{seconds:02}")
    }
}

/// Width in pixels of `text` at `style`/`scale` via `GetTextExtentPoint32W`; 0 on failure.
/// Single-run measurement used for clock placement, menu rows, find-bar pieces and playlist
/// columns; restores the DC's previous font and deletes the temporary HFONT.
pub(super) fn measure_text(
    surface: &DibSurface,
    style: &text_paint::TextStyle,
    text: &str,
    scale: f32,
) -> i32 {
    unsafe {
        let font = text_paint::create_font(
            text_paint::scaled(text_paint::LEVEL_FONT_PIXELS[style.level as usize], scale),
            style,
        );
        if font.0.is_null() {
            return 0;
        }

        let previous = SelectObject(surface.dc, font);
        let wide: Vec<u16> = text.encode_utf16().collect();
        let mut extent = SIZE::default();
        let measured = GetTextExtentPoint32W(surface.dc, &wide, &mut extent).as_bool();
        let _ = SelectObject(surface.dc, previous);
        let _ = windows::Win32::Graphics::Gdi::DeleteObject(font);

        if measured {
            extent.cx
        } else {
            0
        }
    }
}

/// Display scale factor sanitized against 96 DPI: `dpi == 0` falls back to `BASE_DPI` (96, 1.0x);
/// `from_factor` maps non-finite/<= 0 to 1.0 and derives `dpi` rounded (min 1) while keeping
/// `factor` as given. CONTRACT: `scaled` uses `factor`; `dpi()` is the rounded cache key.
#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct DpiScale {
    dpi: u32,
    factor: f32,
}

impl DpiScale {
    pub(crate) const BASE_DPI: u32 = 96;

    pub(crate) fn from_dpi(dpi: u32) -> Self {
        let dpi = if dpi == 0 { Self::BASE_DPI } else { dpi };
        Self {
            dpi,
            factor: dpi as f32 / Self::BASE_DPI as f32,
        }
    }

    pub(crate) fn from_factor(factor: f32) -> Self {
        let factor = if factor.is_finite() && factor > 0.0 {
            factor
        } else {
            1.0
        };
        let dpi = (factor * Self::BASE_DPI as f32).round().max(1.0) as u32;
        Self { dpi, factor }
    }

    pub(crate) fn dpi(self) -> u32 {
        self.dpi
    }

    pub(crate) fn factor(self) -> f32 {
        self.factor
    }

    pub(crate) fn scaled(self, pixels: i32) -> i32 {
        text_paint::scaled(pixels, self.factor)
    }
}

/// Text measurement seam for chrome layout: production impls measure through a GDI surface
/// (`DibSurface`, `GdiTextMeasurer`), tests use `FixedWidthMeasurer` (headless, deterministic).
/// CONTRACT: `measure_run` returns `columns[0] == 0` + one column per char (`vec![0]` fallback).
pub(crate) trait TextMeasurer {
    fn measure_width(&self, style: &text_paint::TextStyle, text: &str, scale: DpiScale) -> i32;
    fn measure_run(&self, style: &text_paint::TextStyle, text: &str, scale: DpiScale) -> Vec<i32>;
}

impl TextMeasurer for DibSurface {
    fn measure_width(&self, style: &text_paint::TextStyle, text: &str, scale: DpiScale) -> i32 {
        measure_text(self, style, text, scale.factor())
    }

    fn measure_run(&self, style: &text_paint::TextStyle, text: &str, scale: DpiScale) -> Vec<i32> {
        measure_run(self, style, text, scale.factor())
    }
}

thread_local! {
    /// Pooled 1x1 GDI scratch surface per thread, created lazily by `GdiTextMeasurer::with_surface`
    /// to avoid a DIB allocation per measure; released by `release_scratch_measure_surface`.
    static SCRATCH_MEASURE_SURFACE: std::cell::RefCell<Option<DibSurface>> =
        const { std::cell::RefCell::new(None) };
}

/// Drop this thread's pooled 1x1 measure surface; called from
/// `src/ui/preview_window.rs::release_idle_surfaces` once nothing is on screen. The next
/// `GdiTextMeasurer` call recreates it lazily.
pub(crate) fn release_scratch_measure_surface() {
    SCRATCH_MEASURE_SURFACE.with(|cell| {
        if let Ok(mut cell) = cell.try_borrow_mut() {
            *cell = None;
        }
    });
}

/// Production `TextMeasurer` backed by the thread-local 1x1 `SCRATCH_MEASURE_SURFACE`.
/// CONTRACT: `with_surface` yields `None` if `DibSurface::create(1, 1)` fails; `measure_width`
/// then returns 0 and `measure_run` `vec![0]`.
#[derive(Clone, Copy, Default)]
pub(crate) struct GdiTextMeasurer;

impl GdiTextMeasurer {
    pub(crate) fn with_surface<R>(f: impl FnOnce(&DibSurface) -> R) -> Option<R> {
        SCRATCH_MEASURE_SURFACE.with(|cell| {
            let mut cell = cell.borrow_mut();
            if cell.is_none() {
                *cell = DibSurface::create(1, 1);
            }
            cell.as_ref().map(f)
        })
    }
}

impl TextMeasurer for GdiTextMeasurer {
    fn measure_width(&self, style: &text_paint::TextStyle, text: &str, scale: DpiScale) -> i32 {
        Self::with_surface(|surface| measure_text(surface, style, text, scale.factor()))
            .unwrap_or(0)
    }

    fn measure_run(&self, style: &text_paint::TextStyle, text: &str, scale: DpiScale) -> Vec<i32> {
        Self::with_surface(|surface| measure_run(surface, style, text, scale.factor()))
            .unwrap_or_else(|| vec![0])
    }
}

/// Deterministic `TextMeasurer` for headless layout tests (`cfg(test)`): every char advances
/// `char_width_px` scaled by `DpiScale::factor`.
#[cfg(test)]
#[derive(Clone, Copy)]
pub(crate) struct FixedWidthMeasurer {
    pub(crate) char_width_px: f32,
}

#[cfg(test)]
impl FixedWidthMeasurer {
    pub(crate) const fn new(char_width_px: f32) -> Self {
        Self { char_width_px }
    }
}

#[cfg(test)]
impl TextMeasurer for FixedWidthMeasurer {
    fn measure_width(&self, _style: &text_paint::TextStyle, text: &str, scale: DpiScale) -> i32 {
        (text.chars().count() as f32 * self.char_width_px * scale.factor()).round() as i32
    }

    fn measure_run(&self, _style: &text_paint::TextStyle, text: &str, scale: DpiScale) -> Vec<i32> {
        let mut columns = Vec::with_capacity(text.chars().count() + 1);
        columns.push(0);
        for idx in 1..=text.chars().count() {
            columns.push((idx as f32 * self.char_width_px * scale.factor()).round() as i32);
        }
        columns
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn releasing_the_scratch_measure_surface_gives_it_back() {
        let _ = GdiTextMeasurer::with_surface(|_| ());
        assert!(
            SCRATCH_MEASURE_SURFACE.with(|cell| cell.borrow().is_some()),
            "the thread has a pooled 1x1 measure surface"
        );

        release_scratch_measure_surface();

        assert!(
            SCRATCH_MEASURE_SURFACE.with(|cell| cell.borrow().is_none()),
            "and gives it back once nothing is on screen"
        );
    }
}
