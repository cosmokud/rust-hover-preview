//! Shared GDI painting layer for previews and chrome that draw their own page (text, archive
//! listing, audio card, pin chrome). A page is runs of text on the theme background painted into a
//! top-down 32-bit DIB and returned as an opaque BGRA frame (`DibSurface::pixels`) — the same frame
//! shape a decoded image arrives in, so downstream layers (layered surface, spinner, hover generation
//! check) are unchanged.
//!
//! Owns `DibSurface`, `TextMetrics`/`LEVEL_METRICS`, `FontCache`/`RunPainter`, `paint_run`/`fill_rect`
//! and theme color helpers; page models stay in `src/text/text_preview/`, `src/text/archive_preview.rs`
//! and `src/text/audio_preview/`.

use crate::config::config::sanitize_text_font_scale_percent;
use once_cell::sync::Lazy;
use std::cell::RefCell;
use std::sync::{Arc, Mutex};
use syntect::highlighting::{Color, FontStyle, Style};
use windows::core::PCWSTR;
use windows::Win32::Foundation::{COLORREF, RECT, SIZE};
use windows::Win32::Graphics::Gdi::{
    CreateCompatibleDC, CreateDIBSection, CreateFontW, DeleteDC, DeleteObject, ExtTextOutW,
    GdiFlush, GetTextExtentExPointW, GetTextExtentPoint32W, GetTextMetricsW, SelectObject,
    SetBkColor, SetBkMode, SetTextColor, TextOutW, BITMAPINFO, BITMAPINFOHEADER, BI_RGB,
    CLEARTYPE_QUALITY, CLIP_DEFAULT_PRECIS, DEFAULT_CHARSET, DIB_RGB_COLORS, ETO_CLIPPED,
    ETO_OPAQUE, FF_MODERN, FIXED_PITCH, HBITMAP, HDC, HFONT, HGDIOBJ, OPAQUE, OUT_TT_PRECIS,
    TEXTMETRICW, TRANSPARENT,
};

/// Size level count: `0` = body, `1..=4` = heading sizes (`src/text/text_preview/markdown.rs::heading_size_level` maps h1..h6 to `1..=4`).
pub(crate) const SIZE_LEVELS: usize = 5;
/// Font cell height per level. UNIT: logical px at scale 1.0 (`scaled(LEVEL_FONT_PIXELS[level], scale)`).
pub(crate) const LEVEL_FONT_PIXELS: [i32; SIZE_LEVELS] = [13, 20, 17, 15, 14];
/// Extra leading added to `tmHeight + tmExternalLeading` per level. UNIT: logical px at scale 1.0.
pub(crate) const LEVEL_EXTRA_LEADING: [i32; SIZE_LEVELS] = [0, 8, 6, 3, 0];
/// Body-text size level (`0`); headings use `1..=4`.
pub(crate) const BODY_LEVEL: u8 = 0;

/// Page margin. UNIT: logical px at scale 1.0 (scaled into `TextMetrics::padding`).
pub(crate) const PADDING_PIXELS: f32 = 12.0;
/// Block-quote bar width. UNIT: logical px at scale 1.0 (scaled into `TextMetrics::quote_bar`).
pub(crate) const QUOTE_BAR_PIXELS: i32 = 4;

/// Scrollbar for documents longer than the frame: groove width and right-edge margin kept clear. UNIT: logical px at scale 1.0 (`TextMetrics::scrollbar_space`).
pub(crate) const SCROLLBAR_WIDTH_PIXELS: i32 = 6;
pub(crate) const SCROLLBAR_MARGIN_PIXELS: i32 = 4;

/// Default face (`plain_style`/`text_style`): Consolas — ships with Windows, fixed pitch, box-drawing
/// glyphs for NFO art, same advance across bold/italic so `chars * advance` works for glyphs the face
/// carries. GOTCHA: no CJK glyphs — GDI substitutes a linked fallback at widths of its own, so
/// non-ASCII runs are measured via `character_advances`.
pub(crate) const FONT_FACE: &str = "Consolas";

/// Display DPI clamp for `TextMetrics::new`. UNIT: DPI (96 = 100%).
pub(crate) const MIN_DPI: u32 = 48;
pub(crate) const MAX_DPI: u32 = 480;

/// Combined display/font scale bounds (`TextMetrics::new`, `for_screen_height`); UNIT: dimensionless
/// (1.0 = 96 DPI or 1080 px at 100%). WHY: hand-edited percent (`1..=1000`) * DPI (`48..=480`) would ask GDI for useless glyph sizes.
pub(crate) const MIN_SCALE: f32 = 0.25;
pub(crate) const MAX_SCALE: f32 = 16.0;

/// Anchor screen height for text/archive font size: the 1920×1080 display's height the 100% size was
/// designed for. Scale = `screen_height / TEXT_FONT_REFERENCE_HEIGHT * percent / 100`, so the same
/// Preview Settings → Text → Font Size percentage takes the same fraction of any monitor's pixel
/// height regardless of DPI scaling (taller display = more pixels, not a larger page).
pub(crate) const TEXT_FONT_REFERENCE_HEIGHT: u32 = 1080;

/// Convert a syntect `Color` to `[r, g, b]` 8-bit channels (not GDI `COLORREF`; see `colorref`).
pub(crate) fn rgb(color: Color) -> [u8; 3] {
    [color.r, color.g, color.b]
}

/// Rec. 709 luma on sRGB-encoded bytes: `(0.2126 r + 0.7152 g + 0.0722 b) / 255`; `> 0.5` = light page. NOT WCAG relative luminance (see `relative_luminance`/`contrast_ratio`).
pub(crate) fn luminance(color: [u8; 3]) -> f32 {
    (0.2126 * color[0] as f32 + 0.7152 * color[1] as f32 + 0.0722 * color[2] as f32) / 255.0
}

/// Per-channel linear mix: `amount` 0.0 -> `base`, 1.0 -> `other` (rounded to `u8`); UNIT: `amount` 0.0..=1.0.
pub(crate) fn blend(base: [u8; 3], other: [u8; 3], amount: f32) -> [u8; 3] {
    let mix = |a: u8, b: u8| (a as f32 + (b as f32 - a as f32) * amount).round() as u8;
    [
        mix(base[0], other[0]),
        mix(base[1], other[1]),
        mix(base[2], other[2]),
    ]
}

/// Pull `color` toward black on a light page (`luminance(background) > 0.5`) or white on a dark one
/// until `|luminance(result) - luminance(background)| >= 0.45` (<=8 steps of 25% blend); luminance
/// difference floor, not WCAG — use `readable_contrast` for ratio floors.
pub(crate) fn readable(color: [u8; 3], background: [u8; 3]) -> [u8; 3] {
    let on_light_page = luminance(background) > 0.5;
    let limit = 0.45;
    let target = if on_light_page {
        [0, 0, 0]
    } else {
        [255, 255, 255]
    };

    let mut result = color;
    for _ in 0..8 {
        let difference = (luminance(result) - luminance(background)).abs();
        if difference >= limit {
            break;
        }
        result = blend(result, target, 0.25);
    }

    result
}

/// WCAG 2.x relative luminance: sRGB channels linearised (`<= 0.04045` -> `/12.92`, else `((v+0.055)/1.055)^2.4`), weighted 0.2126/0.7152/0.0722; UNIT: 0.0..=1.0.
fn relative_luminance(color: [u8; 3]) -> f32 {
    fn channel(value: u8) -> f32 {
        let value = value as f32 / 255.0;
        if value <= 0.04045 {
            value / 12.92
        } else {
            ((value + 0.055) / 1.055).powf(2.4)
        }
    }
    0.2126 * channel(color[0]) + 0.7152 * channel(color[1]) + 0.0722 * channel(color[2])
}

/// WCAG contrast ratio `(Lmax + 0.05) / (Lmin + 0.05)` from `relative_luminance`; UNIT: ratio 1.0..=21.0
/// (same color = 1.0, black on white = 21.0). Used by `readable_contrast` for info-panel ink floors
/// (`src/text/pin_chrome/primitives.rs::INFO_PANEL_CAPTION_CONTRAST`/`INFO_PANEL_VALUE_CONTRAST`).
pub(crate) fn contrast_ratio(one: [u8; 3], other: [u8; 3]) -> f32 {
    let (a, b) = (relative_luminance(one), relative_luminance(other));
    (a.max(b) + 0.05) / (a.min(b) + 0.05)
}

/// Pull `color` toward black on a light page (`luminance(background) > 0.5`) or white on a dark one
/// until its WCAG contrast against `background` reaches `minimum` (UNIT: ratio 1.0..=21.0). CONTRACT:
/// returns `color` unchanged if it already clears `minimum` (theme ink keeps its hue); else the least
/// clearing blend from 12-step bisection, or the full target if even that misses `minimum`.
pub(crate) fn readable_contrast(color: [u8; 3], background: [u8; 3], minimum: f32) -> [u8; 3] {
    if contrast_ratio(color, background) >= minimum {
        return color;
    }
    let toward = if luminance(background) > 0.5 {
        [0, 0, 0]
    } else {
        [255, 255, 255]
    };

    // Contrast rises as the blend approaches `toward`: bisection finds the least clearing blend (no fixed
    // step overshoot); 12 steps resolve within 1/4096.
    let (mut low, mut high) = (0.0f32, 1.0f32);
    for _ in 0..12 {
        let middle = (low + high) / 2.0;
        if contrast_ratio(blend(color, toward, middle), background) >= minimum {
            high = middle;
        } else {
            low = middle;
        }
    }
    blend(color, toward, high)
}

/// One run's drawing style: RGB ink, optional background, decoration flags, size level and face.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct TextStyle {
    pub(crate) foreground: [u8; 3],
    pub(crate) background: Option<[u8; 3]>,
    pub(crate) bold: bool,
    pub(crate) italic: bool,
    pub(crate) underline: bool,
    pub(crate) strike: bool,
    /// Size level into `LEVEL_FONT_PIXELS`; must be `< SIZE_LEVELS` (`character_advances` indexes directly; `TextStyleKey::of` clamps its own copy).
    pub(crate) level: u8,
    pub(crate) face: &'static str,
}

pub(crate) fn plain_style(level: u8) -> TextStyle {
    TextStyle {
        foreground: [0, 0, 0],
        background: None,
        bold: false,
        italic: false,
        underline: false,
        strike: false,
        level,
        face: FONT_FACE,
    }
}

pub(crate) fn text_style(style: &Style, level: u8) -> TextStyle {
    TextStyle {
        foreground: rgb(style.foreground),
        background: None,
        bold: style.font_style.contains(FontStyle::BOLD),
        italic: style.font_style.contains(FontStyle::ITALIC),
        underline: style.font_style.contains(FontStyle::UNDERLINE),
        strike: false,
        level,
        face: FONT_FACE,
    }
}

/// Scale a logical pixel length and round to nearest, flooring at 1 so sizes never vanish.
pub(crate) fn scaled(pixels: i32, scale: f32) -> i32 {
    ((pixels as f32) * scale).round().max(1.0) as i32
}

// ------------------------------------------------------------- character cells

/// Capacity of the per-thread LRU `CHARACTER_ADVANCES` cache; a screenful of mixed CJK is a few hundred runs and scroll/caret/drag re-ask for the same runs.
const CHARACTER_ADVANCES_MAX_ENTRIES: usize = 2048;

/// Cache key: drawn pixel height, `TextStyleKey` (face, clamped level, decorations) and full run text; ink and raw `scale` excluded.
#[derive(Clone, PartialEq, Eq, Hash)]
struct AdvanceKey {
    /// Font cell height in pixels (`scaled(LEVEL_FONT_PIXELS[level], scale)`): two scales rounding to the same height share an entry.
    pixels: i32,
    style: TextStyleKey,
    text: String,
}

thread_local! {
    /// Per-thread 1x1 `DibSurface` for measuring (`GetTextExtentExPointW` needs a DC, not a font); lazily rebuilt after `release_measure_surface`.
    static MEASURE_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };

    static CHARACTER_ADVANCES: RefCell<crate::cache::BoundedCache<AdvanceKey, Arc<[i32]>>> =
        RefCell::new(crate::cache::BoundedCache::new(CHARACTER_ADVANCES_MAX_ENTRIES));
}

/// Empty this thread's `CHARACTER_ADVANCES` cache; called by `src/ui/preview_window.rs::clear_idle_caches` (away/idle flush via `src/app/away_flush.rs::flush_the_caches`).
/// Thread-local: only the calling thread's map is cleared; the next measured run re-measures.
pub(crate) fn clear_character_advances() {
    CHARACTER_ADVANCES.with(|held| {
        if let Ok(mut cache) = held.try_borrow_mut() {
            cache.clear();
        }
    });
}

/// Drop this thread's 1x1 `MEASURE_SURFACE`; called by `src/ui/preview_window.rs::release_idle_surfaces` (away/idle flush) once nothing is on screen.
/// The next `measure_character_advances` recreates it.
pub(crate) fn release_measure_surface() {
    MEASURE_SURFACE.with(|surface| {
        if let Ok(mut surface) = surface.try_borrow_mut() {
            *surface = None;
        }
    });
}

/// Per-`char` advance widths for `text` at `style`/`scale`, or `None` for ASCII-only text / GDI failure.
///
/// ASCII fast path: every ASCII glyph is one cell at every Consolas size/style, so layout keeps
/// `chars * advance`. Non-ASCII may hit a GDI-linked fallback face (Consolas has no CJK) at widths of
/// its own; counted as one cell per char it lays out shorter than drawn, putting the next run inside
/// its ink and clipping the tail (see `src/text/text_preview/layout.rs`: `wrap_line`,
/// `placed_run`, `cell_edge`/`LaidRun`). CONTRACT: one entry per `char`
/// (not per UTF-16 code unit) — `GetTextExtentExPointW` reports columns per code unit and
/// `measure_character_advances` folds a char's units into its end column. Cached per thread by
/// `AdvanceKey` (successful measurements only). GOTCHA: indexes `LEVEL_FONT_PIXELS[style.level]`
/// directly, so `style.level < SIZE_LEVELS` must hold (`TextStyleKey::of` clamps only its own copy).
pub(crate) fn character_advances(style: &TextStyle, text: &str, scale: f32) -> Option<Arc<[i32]>> {
    if text.is_ascii() {
        return None;
    }

    let key = AdvanceKey {
        pixels: scaled(LEVEL_FONT_PIXELS[style.level as usize], scale),
        style: TextStyleKey::of(style),
        text: text.to_string(),
    };

    if let Some(held) = CHARACTER_ADVANCES.with(|held| held.borrow_mut().get(&key).cloned()) {
        return Some(held);
    }

    let advances = measure_character_advances(style, text, scale)?;
    CHARACTER_ADVANCES.with(|held| {
        held.borrow_mut().insert(key, Arc::clone(&advances));
    });

    Some(advances)
}

/// Width in pixels of `text` at `style`: sum of measured per-`char` advances when `character_advances`
/// returns `Some` (non-ASCII), else `chars().count() * advance.max(1)` (ASCII or failed measurement);
/// `advance` is `TextMetrics::advance` in pixels, floored at 1.
pub(crate) fn run_width(style: &TextStyle, text: &str, advance: i32, scale: f32) -> i32 {
    match character_advances(style, text, scale) {
        Some(advances) => advances.iter().sum(),
        None => text.chars().count() as i32 * advance.max(1),
    }
}

/// Cut `text` to `room` pixels at `style`, appending `…`; uses `run_width`, so CJK is cut on measured
/// advances, not Latin cell counts. CONTRACT: unchanged if it fits; `""` when `room <= 0` or no non-empty
/// prefix + `…` fits (callers rely on dropping a roomless name rather than drawing a lone ellipsis over
/// the neighbour). Result is the longest prefix with `run_width(prefix) + run_width("…") <= room`, found
/// by bisection over `char` boundaries.
pub(crate) fn fit_to_width(
    style: &TextStyle,
    text: &str,
    room: i32,
    advance: i32,
    scale: f32,
) -> String {
    if room <= 0 {
        return String::new();
    }
    if run_width(style, text, advance, scale) <= room {
        return text.to_string();
    }

    let ellipsis = run_width(style, "…", advance, scale);
    let budget = room - ellipsis;
    if budget <= 0 {
        return String::new();
    }

    // Bisect char boundaries for the longest prefix fitting `budget`: `run_width` only grows with the prefix.
    let boundaries: Vec<usize> = text.char_indices().skip(1).map(|(at, _)| at).collect();
    let (mut low, mut high) = (0usize, boundaries.len());
    while low < high {
        let middle = low + (high - low) / 2;
        if run_width(style, &text[..boundaries[middle]], advance, scale) <= budget {
            low = middle + 1;
        } else {
            high = middle;
        }
    }

    match low.checked_sub(1).map(|index| boundaries[index]) {
        Some(at) => format!("{}…", &text[..at]),
        None => String::new(),
    }
}

/// Measure one run through the thread's 1x1 `MEASURE_SURFACE` (own font, not `FontCache`):
/// `GetTextExtentExPointW` cumulative end columns -> per-`char` advances; `None` on empty/DC/font/GDI failure.
fn measure_character_advances(style: &TextStyle, text: &str, scale: f32) -> Option<Arc<[i32]>> {
    let wide: Vec<u16> = text.encode_utf16().collect();
    if wide.is_empty() {
        return None;
    }

    MEASURE_SURFACE.with(|surface| {
        let mut surface = surface.borrow_mut();
        if surface.is_none() {
            *surface = DibSurface::create(1, 1);
        }
        let surface = surface.as_ref()?;

        let font = create_font(
            scaled(LEVEL_FONT_PIXELS[style.level as usize], scale),
            style,
        );
        if font.0.is_null() {
            return None;
        }

        let mut partial = vec![0i32; wide.len()];
        let mut extent = SIZE::default();
        // SAFETY: `wide`/`partial`/`extent` are live and length-matched; the created font is selected
        // and restored around the measure and deleted before returning.
        let measured = unsafe {
            let previous = SelectObject(surface.dc, font);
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
            let _ = DeleteObject(font);
            measured
        };

        if !measured {
            return None;
        }

        // `partial[units - 1]` is this char's last UTF-16 unit end column; delta from the previous end is its
        // advance (non-BMP chars are 2 units -> 1 entry).
        let mut advances = Vec::with_capacity(text.chars().count());
        let mut units = 0usize;
        let mut before = 0i32;
        for character in text.chars() {
            units += character.len_utf16();
            let ends = partial[units - 1];
            advances.push(ends - before);
            before = ends;
        }

        Some(Arc::from(advances))
    })
}

// -------------------------------------------------------------------- metrics

/// Capacity of the global LRU `LEVEL_METRICS` cache keyed by `MetricsKey`; a miss creates/deletes one font and one bold-ink DIB per level.
const LEVEL_METRICS_MAX_ENTRIES: usize = 16;

/// Per-level GDI metrics at one scale: advance, line height and bold-ink band rows relative to line top (`ink_top`/`ink_bottom`).
#[derive(Clone, Copy)]
struct LevelMetrics {
    advance: [i32; SIZE_LEVELS],
    line_height: [i32; SIZE_LEVELS],
    ink_top: [i32; SIZE_LEVELS],
    ink_bottom: [i32; SIZE_LEVELS],
}

/// Cache key for `LEVEL_METRICS`: `Dpi` for audio cards (`TextMetrics::new`), `ScreenHeight` for
/// text/archive pages (`TextMetrics::for_screen_height`). INVARIANT: variants never collide — equal
/// numbers (96 dpi vs 96 px) derive different scales. Fields are post-clamp/post-sanitize.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum MetricsKey {
    Dpi(u32, u32),
    ScreenHeight(u32, u32),
}

static LEVEL_METRICS: Lazy<Mutex<crate::cache::BoundedCache<MetricsKey, LevelMetrics>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(LEVEL_METRICS_MAX_ENTRIES)));

/// Empty `LEVEL_METRICS`; called by `src/app/away_flush.rs::flush_the_caches` (away flush); next card/page paint re-measures.
pub(crate) fn clear_level_metrics() {
    if let Ok(mut cache) = LEVEL_METRICS.lock() {
        cache.clear();
    }
}

/// Scaled font metrics for one `MetricsKey`, cached in `LEVEL_METRICS`; every pixel field is already scaled.
/// `ink_top`/`ink_bottom`: first/last rows of a line box filled by the level's bold face (as drawn; layouts centre ink, not box).
pub(crate) struct TextMetrics {
    pub(crate) scale: f32,
    pub(crate) padding: i32,
    pub(crate) quote_bar: i32,
    pub(crate) advance: [i32; SIZE_LEVELS],
    pub(crate) line_height: [i32; SIZE_LEVELS],
    pub(crate) ink_top: [i32; SIZE_LEVELS],
    pub(crate) ink_bottom: [i32; SIZE_LEVELS],
}

impl TextMetrics {
    /// Metrics for an audio card at the display's `dpi` (card size is a share of the display work
    /// area; font follows display scale). `font_scale_percent` is the card's text percent on top of
    /// DPI (`src/ui/preview_window/dimensions.rs::audio_font_scale_percent`); both multiply into one
    /// scale, so glyphs/line spacing/padding/quote bar grow together. Clamps: `dpi` `MIN_DPI..=MAX_DPI`,
    /// percent `sanitize_text_font_scale_percent`, scale `MIN_SCALE..=MAX_SCALE`. Key: `MetricsKey::Dpi(dpi, percent)`.
    pub(crate) fn new(dc: HDC, dpi: u32, font_scale_percent: u32) -> Option<Self> {
        let dpi = dpi.clamp(MIN_DPI, MAX_DPI);
        let font_scale_percent = sanitize_text_font_scale_percent(font_scale_percent);
        let font_scale = font_scale_percent as f32 / 100.0;
        // WHY MAX_SCALE: past ~16x the config asks for a handful of glyphs per screen, where GDI font sizes stop being useful.
        let scale = (dpi as f32 / 96.0 * font_scale).clamp(MIN_SCALE, MAX_SCALE);

        Self::measured(dc, MetricsKey::Dpi(dpi, font_scale_percent), scale)
    }

    /// Metrics for a text/archive page: glyphs follow the display's full pixel `screen_height` (machine
    /// pixels, `src/ui/preview_window/displays.rs::Display::screen_height`), not DPI; `font_scale_percent`
    /// is the Preview Settings → Text → Font Size value (`config.text_font_scale_percent`). Scale =
    /// `screen_height / TEXT_FONT_REFERENCE_HEIGHT * percent / 100`, anchored at 1080 px, so `125%` takes
    /// the same share of every monitor whatever Windows DPI scaling (taller display = more pixels, not a
    /// larger page). Clamps: `screen_height` >= 1, percent `sanitize_text_font_scale_percent`, scale
    /// `MIN_SCALE..=MAX_SCALE`. Key: `MetricsKey::ScreenHeight(screen_height, percent)`.
    pub(crate) fn for_screen_height(
        dc: HDC,
        screen_height: u32,
        font_scale_percent: u32,
    ) -> Option<Self> {
        let screen_height = screen_height.max(1);
        let font_scale_percent = sanitize_text_font_scale_percent(font_scale_percent);
        let font_scale = font_scale_percent as f32 / 100.0;
        let scale = (screen_height as f32 / TEXT_FONT_REFERENCE_HEIGHT as f32 * font_scale)
            .clamp(MIN_SCALE, MAX_SCALE);

        Self::measured(
            dc,
            MetricsKey::ScreenHeight(screen_height, font_scale_percent),
            scale,
        )
    }

    fn measured(dc: HDC, key: MetricsKey, scale: f32) -> Option<Self> {
        let levels = level_metrics(dc, key, scale)?;

        Some(Self {
            scale,
            padding: scaled(PADDING_PIXELS as i32, scale),
            quote_bar: scaled(QUOTE_BAR_PIXELS, scale),
            advance: levels.advance,
            line_height: levels.line_height,
            ink_top: levels.ink_top,
            ink_bottom: levels.ink_bottom,
        })
    }

    pub(crate) fn indent(&self, characters: u8) -> i32 {
        characters as i32 * self.advance[BODY_LEVEL as usize]
    }

    /// Horizontal pixels kept clear at the right edge for scrollbar + margin: `scaled(SCROLLBAR_WIDTH_PIXELS + SCROLLBAR_MARGIN_PIXELS, scale)`.
    pub(crate) fn scrollbar_space(&self) -> i32 {
        scaled(SCROLLBAR_WIDTH_PIXELS + SCROLLBAR_MARGIN_PIXELS, self.scale)
    }

    /// Scaled scrollbar groove width in pixels, floored at 1.
    pub(crate) fn scrollbar_width(&self) -> i32 {
        scaled(SCROLLBAR_WIDTH_PIXELS, self.scale).max(1)
    }
}

/// `LevelMetrics` for `key` at `scale` from `LEVEL_METRICS`, or measure + insert on a miss. Lock is
/// dropped across `measure_levels` (no GDI under mutex); a poisoned lock skips the cache.
fn level_metrics(dc: HDC, key: MetricsKey, scale: f32) -> Option<LevelMetrics> {
    if let Ok(mut cache) = LEVEL_METRICS.lock() {
        if let Some(cached) = cache.get(&key) {
            return Some(*cached);
        }
    }

    let measured = measure_levels(dc, scale)?;

    if let Ok(mut cache) = LEVEL_METRICS.lock() {
        cache.insert(key, measured);
    }

    Some(measured)
}

/// Measure all `SIZE_LEVELS` against `dc`, leaving no font behind: per level create/select plain font,
/// read `TEXTMETRICW` (`tmHeight + tmExternalLeading + scaled(LEVEL_EXTRA_LEADING)`), sample `'0'` cell
/// advance (`GetTextExtentPoint32W`), restore/delete, then `bold_ink_band`. `None` on failure or `extent.cx <= 0`.
fn measure_levels(dc: HDC, scale: f32) -> Option<LevelMetrics> {
    let mut advance = [0i32; SIZE_LEVELS];
    let mut line_height = [0i32; SIZE_LEVELS];
    let mut ink_top = [0i32; SIZE_LEVELS];
    let mut ink_bottom = [0i32; SIZE_LEVELS];

    for level in 0..SIZE_LEVELS {
        let pixels = scaled(LEVEL_FONT_PIXELS[level], scale);
        let font = create_font(pixels, &plain_style(level as u8));
        if font.0.is_null() {
            return None;
        }

        let mut keep = false;
        unsafe {
            let previous = SelectObject(dc, font);

            let mut metrics = TEXTMETRICW::default();
            let measured = GetTextMetricsW(dc, &mut metrics).as_bool();

            // Fixed-pitch face: one `'0'` cell advance is the run advance at this level.
            let sample = [b'0' as u16];
            let mut extent = SIZE::default();
            let sampled = GetTextExtentPoint32W(dc, &sample, &mut extent).as_bool();

            let _ = SelectObject(dc, previous);
            let _ = DeleteObject(font);

            if measured && sampled && extent.cx > 0 {
                advance[level] = extent.cx;
                line_height[level] = metrics.tmHeight
                    + metrics.tmExternalLeading
                    + scaled(LEVEL_EXTRA_LEADING[level], scale);
                let (top, bottom) =
                    bold_ink_band(level as u8, scale, advance[level], line_height[level])?;
                ink_top[level] = top;
                ink_bottom[level] = bottom;
                keep = true;
            }
        }

        if !keep {
            return None;
        }
    }

    Some(LevelMetrics {
        advance,
        line_height,
        ink_top,
        ink_bottom,
    })
}

/// Rows of a line box filled by `level`'s bold face relative to the line top (`ink_top`/`ink_bottom`):
/// span of tallest glyphs `H`/`l`, not the GDI cell box (leading/descent are not ink; layouts centre
/// ink). Method: black-clear a `DibSurface`, draw white `Hl` at y=`line_height` in the bold face, scan
/// non-zero RGB rows, subtract margin. WHY: GDI metrics locate the cell box, not the ink; the name line is bold.
fn bold_ink_band(level: u8, scale: f32, advance: i32, line_height: i32) -> Option<(i32, i32)> {
    // Capital `H` + ascender `l`: tallest glyphs a line stands in.
    let sample = [b'H' as u16, b'l' as u16];
    let width = advance * sample.len() as i32 + 2;
    // Draw one line-height down in a 3-line-tall bitmap so ink stays inside whatever the face's ascent.
    let margin = line_height;
    let height = line_height * 3;

    let surface = DibSurface::create(width as u32, height as u32)?;
    let font = create_font(
        scaled(LEVEL_FONT_PIXELS[level as usize], scale),
        &TextStyle {
            bold: true,
            ..plain_style(level)
        },
    );

    let mut band = None;
    unsafe {
        // Clear DIB bits to black; text is drawn white (`0x00FF_FFFF`), so non-zero RGB marks ink.
        let stride = width as usize * 4;
        std::ptr::write_bytes(surface.bits, 0, stride * height as usize);

        let previous_font = SelectObject(surface.dc, font);
        // TRANSPARENT background: only glyph ink is written, nothing underneath is painted.
        SetBkMode(surface.dc, TRANSPARENT);
        SetTextColor(surface.dc, COLORREF(0x00FF_FFFF));
        let drawn = TextOutW(surface.dc, 0, margin, &sample).as_bool();
        let _ = SelectObject(surface.dc, previous_font);
        let _ = DeleteObject(font);

        if drawn {
            let rows = height as usize;
            let bytes = std::slice::from_raw_parts(surface.bits as *const u8, stride * rows);
            let mut first = None;
            let mut last = None;
            for row in 0..rows {
                let ink = (0..width as usize).any(|column| {
                    let at = row * stride + column * 4;
                    bytes[at] != 0 || bytes[at + 1] != 0 || bytes[at + 2] != 0
                });
                if ink {
                    first = first.or(Some(row as i32));
                    last = Some(row as i32);
                }
            }
            if let (Some(first), Some(last)) = (first, last) {
                band = Some((first - margin, last - margin));
            }
        }
    }
    band
}

// ------------------------------------------------------------------ painting

/// Memory DC (`CreateCompatibleDC`) with a top-down 32-bit `BI_RGB` DIB selected in: the surface GDI
/// paints preview pages on before `DibSurface::pixels` returns opaque BGRA. `bits`: `width * height * 4` bytes, top-down, byte order B,G,R,A.
pub(crate) struct DibSurface {
    pub(crate) dc: HDC,
    bitmap: HBITMAP,
    previous_bitmap: HGDIOBJ,
    bits: *mut u8,
    pub(crate) width: u32,
    pub(crate) height: u32,
}

impl DibSurface {
    /// Create a `width` x `height` top-down 32-bit surface (`biHeight = -height`); `None` on DC/DIB/bit-pointer failure (handles released).
    pub(crate) fn create(width: u32, height: u32) -> Option<Self> {
        let dc = unsafe { CreateCompatibleDC(None) };
        if dc.0.is_null() {
            return None;
        }

        let info = BITMAPINFO {
            bmiHeader: BITMAPINFOHEADER {
                biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
                biWidth: width as i32,
                biHeight: -(height as i32),
                biPlanes: 1,
                biBitCount: 32,
                biCompression: BI_RGB.0,
                ..Default::default()
            },
            ..Default::default()
        };

        let mut bits: *mut core::ffi::c_void = std::ptr::null_mut();
        let bitmap = unsafe { CreateDIBSection(dc, &info, DIB_RGB_COLORS, &mut bits, None, 0) };
        let Ok(bitmap) = bitmap else {
            unsafe {
                let _ = DeleteDC(dc);
            }
            return None;
        };

        if bits.is_null() {
            unsafe {
                let _ = DeleteObject(bitmap);
                let _ = DeleteDC(dc);
            }
            return None;
        }

        let previous_bitmap = unsafe { SelectObject(dc, bitmap) };

        Some(Self {
            dc,
            bitmap,
            previous_bitmap,
            bits: bits as *mut u8,
            width,
            height,
        })
    }

    /// Copy the surface out as opaque BGRA (`width * height * 4` bytes): GDI writes color but not alpha,
    /// so every pixel's alpha byte is forced to 255 — layers above composite the page as opaque.
    ///
    /// ORDER: `GdiFlush` first: GDI drawing (the runs `paint_run`/`ExtTextOutW` draw) is the calling
    /// thread's batch, and the DIB bits below are read without a GDI call (`surfaces.rs::screen_pixels`
    /// flushes for the same reason).
    pub(crate) fn pixels(&self) -> Vec<u8> {
        // SAFETY: no precondition; flushes this thread's pending GDI batch.
        let _ = unsafe { GdiFlush() };
        let length = self.width as usize * self.height as usize * 4;
        let mut pixels = unsafe { std::slice::from_raw_parts(self.bits, length) }.to_vec();
        // OR two alpha bytes per u64 word: `from_ne_bytes` puts 255 in byte 3 of each pixel in memory on
        // either endianness with no shifting. GOTCHA: GDI leaves alpha untouched over the page colour and
        // writes 0 inside a ClearType glyph, so force every pixel opaque. WHY words: byte loop cost 1.1 ms of 6.8 ms/hover frame.
        let alpha = u64::from_ne_bytes([0, 0, 0, 255, 0, 0, 0, 255]);
        let pairs = length / 8;
        let words =
            unsafe { std::slice::from_raw_parts_mut(pixels.as_mut_ptr() as *mut u64, pairs) };
        for word in words.iter_mut() {
            *word |= alpha;
        }
        // Odd width*height leaves one 4-byte tail pixel: set its alpha directly.
        if !length.is_multiple_of(8) {
            for pixel in pixels[length - 4..].as_chunks_mut::<4>().0 {
                pixel[3] = 255;
            }
        }
        pixels
    }

    /// Raw top-down BGRA DIB bits (`width * height * 4` bytes), valid until drop. No Rust slice into
    /// them may overlap a GDI draw on `dc` (see `src/text/pin_chrome/primitives.rs::surface_pixels`).
    pub(crate) fn bits(&self) -> *mut u8 {
        self.bits
    }

    /// Underlying `HBITMAP` for bitmap-only callers (`src/ui/preview_window/pin_taskbar_buttons.rs::icon_list`,
    /// `src/ui/preview_window/pin_taskbar_mirror.rs::answer_the_thumbnail_request`/`answer_a_live_preview_ask`)
    /// — borrowed, not transferred: `DibSurface::drop` deletes it; do not delete it.
    pub(crate) fn bitmap(&self) -> HBITMAP {
        self.bitmap
    }
}

impl Drop for DibSurface {
    fn drop(&mut self) {
        // ORDER: restore previous bitmap before `DeleteObject` (GDI cannot delete selected objects), then delete DC.
        unsafe {
            let _ = SelectObject(self.dc, self.previous_bitmap);
            let _ = DeleteObject(self.bitmap);
            let _ = DeleteDC(self.dc);
        }
    }
}

/// Owns the `HFONT`s created for one paint, keyed by `TextStyleKey`; `Drop` deletes all. INVARIANT: one
/// scale per cache (key omits `scale`). ORDER: DC must be handed back its previous font before fonts
/// drop (`RunPainter::drop`; `DeleteObject` fails while a font is selected into a DC).
pub(crate) struct FontCache {
    fonts: Vec<(TextStyleKey, HFONT)>,
}

/// Font-selection key: face, level clamped to `0..SIZE_LEVELS`, bold/italic/underline/strike; color/background and raw scale excluded.
#[derive(Clone, PartialEq, Eq, Hash)]
pub(crate) struct TextStyleKey {
    face: &'static str,
    level: u8,
    bold: bool,
    italic: bool,
    underline: bool,
    strike: bool,
}

impl TextStyleKey {
    /// Font key for `style`, clamping `level` to `0..SIZE_LEVELS` (unlike `character_advances`, which indexes directly).
    pub(crate) fn of(style: &TextStyle) -> Self {
        Self {
            face: style.face,
            level: (style.level as usize).min(SIZE_LEVELS - 1) as u8,
            bold: style.bold,
            italic: style.italic,
            underline: style.underline,
            strike: style.strike,
        }
    }
}

impl FontCache {
    pub(crate) fn new() -> Self {
        Self { fonts: Vec::new() }
    }

    /// Cached `HFONT` for `style` at `scale`, created on first use. CONTRACT: owned by this cache until
    /// drop — caller must not `DeleteObject` it and must deselect it first. GOTCHA: `scale` applies only
    /// on creation (key omits it), so one cache = one scale. SAFETY: no precondition beyond `&mut self`; `unsafe` marks the raw GDI handle boundary.
    pub(crate) unsafe fn get(&mut self, style: &TextStyle, scale: f32) -> HFONT {
        let key = TextStyleKey::of(style);
        if let Some((_, font)) = self.fonts.iter().find(|(cached, _)| *cached == key) {
            return *font;
        }

        let pixels = scaled(LEVEL_FONT_PIXELS[key.level as usize], scale);
        let font = create_font(pixels, style);
        self.fonts.push((key, font));
        font
    }
}

impl Drop for FontCache {
    fn drop(&mut self) {
        for (_, font) in &self.fonts {
            unsafe {
                let _ = DeleteObject(*font);
            }
        }
    }
}

/// Create a GDI font at `pixels` cell height for `style` (ClearType, fixed-pitch modern, face `style.face`).
/// CONTRACT: caller owns the `HFONT` and must `DeleteObject` it after deselecting.
pub(crate) fn create_font(pixels: i32, style: &TextStyle) -> HFONT {
    let face: Vec<u16> = style
        .face
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();

    unsafe {
        CreateFontW(
            pixels,
            0,
            0,
            0,
            if style.bold { 700 } else { 400 },
            style.italic as u32,
            style.underline as u32,
            style.strike as u32,
            DEFAULT_CHARSET.0 as u32,
            OUT_TT_PRECIS.0 as u32,
            CLIP_DEFAULT_PRECIS.0 as u32,
            CLEARTYPE_QUALITY.0 as u32,
            FIXED_PITCH.0 as u32 | FF_MODERN.0 as u32,
            PCWSTR(face.as_ptr()),
        )
    }
}

/// `[r, g, b]` -> GDI `COLORREF` (`0x00BBGGRR`: red low byte, green middle, blue high byte).
fn colorref(color: [u8; 3]) -> COLORREF {
    COLORREF(color[0] as u32 | ((color[1] as u32) << 8) | ((color[2] as u32) << 16))
}

/// Draw one piece of a run on `surface` via `ExtTextOutW(ETO_OPAQUE | ETO_CLIPPED)`: fills `rect` with
/// `background` (selected pieces carry the highlight) and clips glyphs to it; text starts at x=`origin`,
/// y=`rect.top`, so `rect` is the clip box. `origin` != `rect.left` for scrolled/clipped runs
/// (`src/text/audio_preview/page.rs::PageRun::origin`; `src/text/pin_chrome/playlist.rs::paint_playlist`
/// marquee rows) and inset/centred callers (`src/text/pin_chrome/caption.rs::paint_title_in` passes
/// `rect.left + 1`); y is always `rect.top`.
///
/// `advances` (non-ASCII only): one width per `char` in whole-run columns, expanded to one `lpDx` entry
/// per UTF-16 code unit, so a mark-cut piece stays at the run's columns (see `character_advances`);
/// `None` for ASCII/fixed-pitch runs; a short slice degrades to `None`. SAFETY: no live Rust slice into
/// `surface.bits()` across the call (GDI writes the DIB via `surface.dc`).
#[allow(clippy::too_many_arguments)] // WHY: surface, piece, origin, clip box, two inks and column table are one draw call.
pub(crate) unsafe fn paint_run(
    surface: &DibSurface,
    text: &str,
    origin: i32,
    rect: RECT,
    foreground: [u8; 3],
    background: [u8; 3],
    advances: Option<&[i32]>,
) {
    if text.is_empty() {
        return;
    }

    let wide: Vec<u16> = text.encode_utf16().collect();
    SetTextColor(surface.dc, colorref(foreground));
    SetBkColor(surface.dc, colorref(background));
    SetBkMode(surface.dc, OPAQUE);

    // `lpDx` takes one entry per UTF-16 code unit: a non-BMP character puts its advance on its first
    // unit and 0 on the trailing surrogate(s).
    let columns = advances.and_then(|advances| {
        let mut expanded = Vec::with_capacity(wide.len());
        let mut counted = advances.iter();
        for character in text.chars() {
            expanded.push(*counted.next()?);
            expanded.extend(std::iter::repeat_n(0, character.len_utf16() - 1));
        }
        (expanded.len() == wide.len()).then_some(expanded)
    });

    let _ = ExtTextOutW(
        surface.dc,
        origin,
        rect.top,
        ETO_OPAQUE | ETO_CLIPPED,
        Some(&rect),
        PCWSTR(wide.as_ptr()),
        wide.len() as u32,
        columns.as_deref().map(<[i32]>::as_ptr),
    );
}

/// Draws text runs into one `DibSurface`: selects a font per `TextStyleKey` change via `FontCache`,
/// remembers the DC's previous font and restores it on drop before `FontCache` deletes fonts
/// (ORDER: GDI cannot delete a font selected into a DC). GOTCHA: the DC is shared by every painter on
/// the surface — after another painter selects a font, call `forget_the_face`.
pub(crate) struct RunPainter<'a> {
    surface: &'a DibSurface,
    fonts: FontCache,
    previous_font: Option<HGDIOBJ>,
    selected: Option<TextStyleKey>,
    scale: f32,
}

impl<'a> RunPainter<'a> {
    pub(crate) fn new(surface: &'a DibSurface, scale: f32) -> Self {
        Self {
            surface,
            fonts: FontCache::new(),
            previous_font: None,
            selected: None,
            scale,
        }
    }

    /// Draw `text` from x=`origin` into clip box `rect` with `style`, `foreground` ink and `background`
    /// fill (also covers the part of `rect` glyphs do not reach; see `paint_run`). `origin` is the text x
    /// — usually `rect.left`, shifted for scrolled/clipped runs and inset/centred by some callers; y is `rect.top`.
    pub(crate) fn draw(
        &mut self,
        text: &str,
        origin: i32,
        rect: RECT,
        style: &TextStyle,
        foreground: [u8; 3],
        background: [u8; 3],
    ) {
        self.draw_at(text, origin, rect, style, foreground, background, None);
    }

    /// `draw` plus `advances`: per-`char` column widths for a non-ASCII run (see `paint_run`/`character_advances`); `None` for ASCII/fixed-pitch runs.
    #[allow(clippy::too_many_arguments)] // WHY: piece, origin, clip box, style, two inks and column table are one draw call.
    pub(crate) fn draw_at(
        &mut self,
        text: &str,
        origin: i32,
        rect: RECT,
        style: &TextStyle,
        foreground: [u8; 3],
        background: [u8; 3],
        advances: Option<&[i32]>,
    ) {
        if text.is_empty() {
            return;
        }

        let key = TextStyleKey::of(style);
        if self.selected.as_ref() != Some(&key) {
            unsafe {
                let font = self.fonts.get(style, self.scale);
                let previous = SelectObject(self.surface.dc, font);
                if self.previous_font.is_none() {
                    self.previous_font = Some(previous);
                }
            }
            self.selected = Some(key);
        }

        unsafe {
            paint_run(
                self.surface,
                text,
                origin,
                rect,
                foreground,
                background,
                advances,
            );
        }
    }

    /// Clear the cached `selected` face without restoring the DC font. Call after another `RunPainter`
    /// sharing this surface's DC selected a font (e.g. `painter`/`small_painter` in
    /// `src/text/pin_chrome/playlist.rs::paint_playlist`), so the next `draw` re-selects. INVARIANT: `previous_font` is kept, so `Drop` still restores the DC's original object.
    pub(crate) fn forget_the_face(&mut self) {
        self.selected = None;
    }
}

impl Drop for RunPainter<'_> {
    fn drop(&mut self) {
        if let Some(previous) = self.previous_font.take() {
            unsafe {
                let _ = SelectObject(self.surface.dc, previous);
            }
        }
    }
}

/// Fill `rect` in `surface` with RGB `color`, clamped to surface bounds (empty/outside is a no-op); writes BGRA alpha 255.
pub(crate) fn fill_rect(surface: &DibSurface, rect: RECT, color: [u8; 3]) {
    let width = surface.width as i32;
    let height = surface.height as i32;
    let left = rect.left.clamp(0, width);
    let right = rect.right.clamp(0, width);
    let top = rect.top.clamp(0, height);
    let bottom = rect.bottom.clamp(0, height);
    if left >= right || top >= bottom {
        return;
    }

    // Fill rows as `u32` words: memory byte order B,G,R,A (`from_ne_bytes([b, g, r, 255])`), so each row
    // slice is one `fill` instead of 4 stores/pixel. WHY words: per-byte loop cost 5.0 ms of a screenful's
    // 6.8 ms on every scrolled frame for a non-page colour.
    let pixel = u32::from_ne_bytes([color[2], color[1], color[0], 255]);
    let words = unsafe {
        std::slice::from_raw_parts_mut(surface.bits() as *mut u32, (width * height) as usize)
    };
    for y in top..bottom {
        let row = &mut words[y as usize * width as usize..(y as usize + 1) * width as usize];
        row[left as usize..right as usize].fill(pixel);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn color_helpers_blend_luminance_and_readable_contrast() {
        assert!((luminance([0, 0, 0]) - 0.0).abs() < 1e-6);
        assert!((luminance([255, 255, 255]) - 1.0).abs() < 1e-6);
        assert_eq!(blend([0, 100, 200], [100, 200, 0], 0.5), [50, 150, 100]);

        // `readable` pulls low-contrast inks away from light/dark pages until |luminance - page luminance| >= 0.45.
        let on_light = readable([240, 240, 240], [255, 255, 255]);
        assert!((luminance(on_light) - luminance([255, 255, 255])).abs() >= 0.45);

        let on_dark = readable([20, 20, 20], [10, 10, 10]);
        assert!((luminance(on_dark) - luminance([10, 10, 10])).abs() >= 0.45);
    }

    #[test]
    fn contrast_ratio_and_readable_contrast_meet_the_wcag_floor() {
        assert!((contrast_ratio([0, 0, 0], [255, 255, 255]) - 21.0).abs() < 0.01);
        assert!((contrast_ratio([50, 60, 70], [50, 60, 70]) - 1.0).abs() < 1e-6);

        // Atom One Light (#FAFAFA page, #986801 numbers; `assets/themes/atom-one-light.tmTheme`) is under 5.5:1, pulled toward black until it clears 5.5 keeping hue (!= black).
        let page = [250, 250, 250];
        let number = [152, 104, 1];
        assert!(contrast_ratio(number, page) < 5.5);
        let readable = readable_contrast(number, page, 5.5);
        assert!(contrast_ratio(readable, page) >= 5.5 - 1e-3);
        assert_ne!(readable, number);
        assert_ne!(readable, [0, 0, 0], "the hue is kept rather than blackened");

        // One Dark Pro (#282C34 page, #D19A66 numbers; `assets/themes/one-dark-pro.tmTheme`) already clears 5.5:1 and is returned unchanged.
        let dark_page = [40, 44, 52];
        let dark_number = [209, 154, 102];
        assert!(contrast_ratio(dark_number, dark_page) >= 5.5);
        assert_eq!(readable_contrast(dark_number, dark_page, 5.5), dark_number);
    }

    /// Text-page font size follows screen height, not DPI: at 125%, 2160 px scales 1.5x 1440 px (same
    /// share of height, more pixels) and 1080 px equals 96 DPI (both scale 1.25), keeping the 100% size
    /// for 1080p meaningful. XREF: `TextMetrics::for_screen_height`, `TextMetrics::new`.
    #[test]
    fn a_text_font_size_is_a_share_of_the_screen_height_not_the_display_dpi() {
        let dc = unsafe { CreateCompatibleDC(None) };
        let on_1440 = TextMetrics::for_screen_height(dc, 1_440, 125).expect("1440 metrics");
        let on_2160 = TextMetrics::for_screen_height(dc, 2_160, 125).expect("2160 metrics");
        let on_1080 = TextMetrics::for_screen_height(dc, 1_080, 125).expect("1080 metrics");
        let at_96_dpi = TextMetrics::new(dc, 96, 125).expect("96 dpi metrics");
        unsafe {
            let _ = DeleteDC(dc);
        }

        assert!(
            (on_2160.scale / on_1440.scale - 1.5).abs() < 1e-5,
            "a 2160-pixel screen draws the same 125% at 1.5 times the scale of a 1440-pixel one: \
             {} vs {}",
            on_2160.scale,
            on_1440.scale
        );
        assert_eq!(
            on_1080.line_height, at_96_dpi.line_height,
            "1080 pixels tall is the anchor the 100% size was written at"
        );
        assert_eq!(on_1080.advance, at_96_dpi.advance);

        let share_of_1440 = on_1440.line_height[BODY_LEVEL as usize] as f32 / 1_440.0;
        let share_of_2160 = on_2160.line_height[BODY_LEVEL as usize] as f32 / 2_160.0;
        assert!(
            (share_of_1440 - share_of_2160).abs() <= 1.0 / 1_440.0,
            "125% takes the same share of each screen's height: {share_of_1440} vs {share_of_2160}"
        );
        assert!(
            on_2160.advance[BODY_LEVEL as usize] > on_1440.advance[BODY_LEVEL as usize],
            "and the taller display draws the same percentage in more pixels"
        );
    }

    #[test]
    fn scaled_and_dib_surface_fill_rect_clip_safely() {
        assert_eq!(scaled(10, 1.0), 10);
        assert_eq!(scaled(10, 1.5), 15);
        assert_eq!(scaled(0, 2.0), 1); // scaled floors at 1

        let surface = DibSurface::create(4, 4).expect("4x4 dib");
        fill_rect(
            &surface,
            RECT {
                left: -2,
                top: -2,
                right: 2,
                bottom: 2,
            },
            [0x11, 0x22, 0x33],
        );
        let px = surface.pixels();
        // Rect (-2,-2,2,2) clips to (0..2,0..2) = BGRA [0x33, 0x22, 0x11, 0xff]; (3,3) stays black, alpha forced 255.
        assert_eq!(&px[0..4], &[0x33, 0x22, 0x11, 0xff]);
        assert_eq!(&px[px.len() - 4..], &[0, 0, 0, 255]);
    }

    /// Away-flush hooks for text paint: `clear_level_metrics` empties `LEVEL_METRICS` and
    /// `release_measure_surface` drops the thread-local 1x1 DIB; next paint rebuilds both.
    /// (`CHARACTER_ADVANCES` is flushed by `src/ui/preview_window.rs::clear_idle_caches`, not exercised here.)
    #[test]
    fn the_away_flush_clears_level_metrics_and_releases_the_measure_surface() {
        let dc = unsafe { CreateCompatibleDC(None) };
        let _ = TextMetrics::new(dc, 96, 100).expect("metrics");
        unsafe {
            let _ = DeleteDC(dc);
        }
        assert!(
            !LEVEL_METRICS.lock().expect("level metrics").is_empty(),
            "a measured level is held"
        );

        clear_level_metrics();
        assert_eq!(
            LEVEL_METRICS.lock().expect("level metrics").len(),
            0,
            "the level metrics are emptied by the away flush"
        );

        MEASURE_SURFACE.with(|surface| *surface.borrow_mut() = DibSurface::create(1, 1));
        release_measure_surface();
        MEASURE_SURFACE.with(|surface| {
            assert!(
                surface.borrow().is_none(),
                "the thread's 1x1 measure surface is released"
            );
        });
    }
}
