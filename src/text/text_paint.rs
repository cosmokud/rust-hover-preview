//! The GDI painting layer the previews that draw their own page share.
//!
//! A text preview and an archive listing are the same kind of thing to the
//! renderer: a page made of runs of text drawn on the theme's own background,
//! painted into a top-down 32-bit DIB section and handed back as a BGRA frame —
//! the frame shape a decoded image arrives in, so everything downstream (the
//! layered surface, the spinner, the hover generation check) is unchanged.
//!
//! What lives here is exactly that: the surface, the font metrics and the fonts
//! grown from them, the color helpers the themes are read through, and the two
//! functions that put text and rectangles on the surface. What a page *is* —
//! documents, windows and selections for text, a tree for an archive — stays
//! with the module that owns it.

use crate::config::config::sanitize_text_font_scale_percent;
use once_cell::sync::Lazy;
use std::cell::RefCell;
use std::sync::{Arc, Mutex};
use syntect::highlighting::{Color, FontStyle, Style};
use windows::core::PCWSTR;
use windows::Win32::Foundation::{COLORREF, RECT, SIZE};
use windows::Win32::Graphics::Gdi::{
    CreateCompatibleDC, CreateDIBSection, CreateFontW, DeleteDC, DeleteObject, ExtTextOutW,
    GetTextExtentExPointW, GetTextExtentPoint32W, GetTextMetricsW, SelectObject, SetBkColor,
    SetBkMode, SetTextColor, TextOutW, BITMAPINFO, BITMAPINFOHEADER, BI_RGB, CLEARTYPE_QUALITY,
    CLIP_DEFAULT_PRECIS, DEFAULT_CHARSET, DIB_RGB_COLORS, ETO_CLIPPED, ETO_OPAQUE, FF_MODERN,
    FIXED_PITCH, HBITMAP, HDC, HFONT, HGDIOBJ, OPAQUE, OUT_TT_PRECIS, TEXTMETRICW, TRANSPARENT,
};

/// Size steps the document model uses: body text, four heading levels.
pub(crate) const SIZE_LEVELS: usize = 5;
pub(crate) const LEVEL_FONT_PIXELS: [i32; SIZE_LEVELS] = [13, 20, 17, 15, 14];
pub(crate) const LEVEL_EXTRA_LEADING: [i32; SIZE_LEVELS] = [0, 8, 6, 3, 0];
pub(crate) const BODY_LEVEL: u8 = 0;

pub(crate) const PADDING_PIXELS: f32 = 12.0;
pub(crate) const QUOTE_BAR_PIXELS: i32 = 4;

/// The scrollbar drawn when a document is longer than the frame: a thin groove
/// near the right edge, and the room kept clear for it.
pub(crate) const SCROLLBAR_WIDTH_PIXELS: i32 = 6;
pub(crate) const SCROLLBAR_MARGIN_PIXELS: i32 = 4;

/// Consolas ships with Windows, is fixed pitch, and carries the box-drawing
/// characters NFO art is made of; bold and italic keep the same advance, which
/// is what lets a layout measure a line by counting characters.
///
/// **Only for the characters the face itself carries.** Consolas has no CJK
/// glyphs, and GDI draws those out of another font it links in — at a width of
/// its own, which a count of characters does not know. A run holding one is
/// measured instead (see [`character_advances`]).
pub(crate) const FONT_FACE: &str = "Consolas";

pub(crate) const MIN_DPI: u32 = 48;
pub(crate) const MAX_DPI: u32 = 480;

/// Bounds on the combined display and font scale, so a hand-edited font size
/// cannot ask for glyphs larger than a screen or smaller than a pixel.
pub(crate) const MIN_SCALE: f32 = 0.25;
pub(crate) const MAX_SCALE: f32 = 16.0;

/// The screen height a text preview's font size is anchored to: 1920×1080, which
/// is the display the 100% size was written for. A text preview's glyphs are a
/// share of the display's own pixel height rather than of the display's DPI, so
/// the same **Font Size** percentage takes the same fraction of the screen on a
/// 1440p monitor and on a 4K one — more pixels on the taller display, which is
/// what keeps the page the same apparent size on both.
pub(crate) const TEXT_FONT_REFERENCE_HEIGHT: u32 = 1080;

pub(crate) fn rgb(color: Color) -> [u8; 3] {
    [color.r, color.g, color.b]
}

pub(crate) fn luminance(color: [u8; 3]) -> f32 {
    (0.2126 * color[0] as f32 + 0.7152 * color[1] as f32 + 0.0722 * color[2] as f32) / 255.0
}

pub(crate) fn blend(base: [u8; 3], other: [u8; 3], amount: f32) -> [u8; 3] {
    let mix = |a: u8, b: u8| (a as f32 + (b as f32 - a as f32) * amount).round() as u8;
    [
        mix(base[0], other[0]),
        mix(base[1], other[1]),
        mix(base[2], other[2]),
    ]
}

/// Pull a color away from the page until it can be read on it.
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

/// The WCAG relative luminance of a color: each sRGB channel linearised and weighted.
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

/// The WCAG contrast ratio between two colors, from 1.0 for the same color to 21.0 for black on
/// white. It is what a person reads text against a page by, so the chrome chooses its inks with
/// it rather than with `luminance`'s plain average (see `readable_contrast`).
pub(crate) fn contrast_ratio(one: [u8; 3], other: [u8; 3]) -> f32 {
    let (a, b) = (relative_luminance(one), relative_luminance(other));
    (a.max(b) + 0.05) / (a.min(b) + 0.05)
}

/// Pull a color away from the page until its WCAG contrast against it reaches `minimum`,
/// blending toward black on a light page and toward white on a dark one. A color that already
/// reads at that contrast is returned unchanged, so a theme's own well-chosen ink keeps its hue.
pub(crate) fn readable_contrast(color: [u8; 3], background: [u8; 3], minimum: f32) -> [u8; 3] {
    if contrast_ratio(color, background) >= minimum {
        return color;
    }
    let toward = if luminance(background) > 0.5 {
        [0, 0, 0]
    } else {
        [255, 255, 255]
    };

    // The contrast rises as the color approaches the target, so a binary search finds the least
    // blend that clears the floor rather than a fixed step that overshoots it.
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

/// How one run of text is drawn: its color, its decorations, its size level and
/// the face it is set in.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct TextStyle {
    pub(crate) foreground: [u8; 3],
    pub(crate) background: Option<[u8; 3]>,
    pub(crate) bold: bool,
    pub(crate) italic: bool,
    pub(crate) underline: bool,
    pub(crate) strike: bool,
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

pub(crate) fn scaled(pixels: i32, scale: f32) -> i32 {
    ((pixels as f32) * scale).round().max(1.0) as i32
}

// ------------------------------------------------------------- character cells

/// How many distinct runs' character cells are held. A screenful of a page with Chinese in it is a
/// few hundred, and what is held is what a scroll, a caret and a drag ask for again with no new
/// text between them.
const CHARACTER_ADVANCES_MAX_ENTRIES: usize = 2048;

/// What a run's character cells are held by: the face and the size it is drawn at, and the run
/// itself.
#[derive(Clone, PartialEq, Eq, Hash)]
struct AdvanceKey {
    /// The font's own pixel size, which is what a glyph's advance is drawn at: two scales that
    /// round to the same size are one answer.
    pixels: i32,
    style: TextStyleKey,
    text: String,
}

thread_local! {
    /// A 1x1 surface to measure on, made once per thread: `GetTextExtentExPointW` is asked of a
    /// device context rather than of a font.
    static MEASURE_SURFACE: RefCell<Option<DibSurface>> = const { RefCell::new(None) };

    static CHARACTER_ADVANCES: RefCell<crate::cache::BoundedCache<AdvanceKey, Arc<[i32]>>> =
        RefCell::new(crate::cache::BoundedCache::new(CHARACTER_ADVANCES_MAX_ENTRIES));
}

/// Give back the character advances measured on this thread, which is what the away flush asks
/// for once nobody is at the keyboard to show a page (see `app::away_flush`).
///
/// It is thread-local like the cache itself: the preview thread's own map is the one a flush on
/// that thread empties, and a caller on another thread clears only its own.
pub(crate) fn clear_character_advances() {
    CHARACTER_ADVANCES.with(|held| {
        if let Ok(mut cache) = held.try_borrow_mut() {
            cache.clear();
        }
    });
}

/// Give back the 1x1 surface this thread measures text on, once nothing of this app's is on screen
/// (see `release_idle_surfaces`). The next measurement makes it again.
pub(crate) fn release_measure_surface() {
    MEASURE_SURFACE.with(|surface| {
        if let Ok(mut surface) = surface.try_borrow_mut() {
            *surface = None;
        }
    });
}

/// The advance of each character of `text`, in the face and at the size `style` is drawn in.
///
/// **A fixed-pitch face is one number a character — for the characters it carries.** Consolas
/// carries the Latin, the box-drawing and the symbols NFO art is made of, and no CJK at all: a
/// Chinese glyph is drawn out of a font the system links in, at a width of its own, which is a
/// width `count * advance` cannot know. A run that is not measured is laid out shorter than it is
/// drawn: the run after it is placed inside its ink and the tail of it is clipped, which is the
/// overlap and the eaten text this answers (see `text_preview::layout`).
///
/// Only a run holding a character outside ASCII is measured. Everything ASCII is one cell a
/// character in every style and at every size Consolas is drawn at, so the common page of source
/// or prose keeps the arithmetic it had and pays nothing for this.
///
/// `GetTextExtentExPointW` answers one column per UTF-16 code unit; the units of a character are
/// folded into the one column that character ends at, so what comes back is one entry per
/// character and not per code unit — which is what a layout, a caret and a selection count in.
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

/// The width of a run of text at a style, measured where a count of characters is not the whole
/// of it.
///
/// A page laid out as `characters × advance` is a page laid out for the characters the face carries.
/// A run holding one it does not — a Chinese glyph, a kana, an emoji — is drawn out of the font the
/// system links in, at a width of its own, so the run is measured instead (see
/// [`character_advances`]). Everything ASCII takes the count, which is the arithmetic every page of
/// source or prose has always had.
pub(crate) fn run_width(style: &TextStyle, text: &str, advance: i32, scale: f32) -> i32 {
    match character_advances(style, text, scale) {
        Some(advances) => advances.iter().sum(),
        None => text.chars().count() as i32 * advance.max(1),
    }
}

/// `text` cut to `room` pixels at a style, with an ellipsis where it was cut — measured, so a name
/// of Chinese is cut where its own glyphs run out rather than where a count of Latin ones would.
///
/// A run that does not fit at all comes back empty rather than as an ellipsis on its own, which is
/// what the callers that cut names rely on: a mark with no room is a mark that would be drawn over
/// what stands beside it.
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

    // The longest prefix that fits, found by bisection over the character boundaries: both
    // measures only grow with the text, so the answer is one boundary and no walk is needed.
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

/// One measurement of one run, through the thread's own scratch surface.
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

        // A character's own advance is the column it ends at less the column the one before it
        // ended at, and a character outside the basic plane is two code units folded into one.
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

/// Advance and line height for each size level at one scale. Answering costs a
/// font created and deleted per level, and the answer depends on nothing but the
/// scale, so a display scale and font size are measured once and kept.
const LEVEL_METRICS_MAX_ENTRIES: usize = 16;

#[derive(Clone, Copy)]
struct LevelMetrics {
    advance: [i32; SIZE_LEVELS],
    line_height: [i32; SIZE_LEVELS],
    ink_top: [i32; SIZE_LEVELS],
    ink_bottom: [i32; SIZE_LEVELS],
}

/// What a metrics entry was measured for. A display's DPI and a display's screen
/// height are two different scales — the audio card is drawn by the first, a page
/// of text by the second — so an entry measured for one is never answered for the
/// other even when the two numbers happen to be equal.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum MetricsKey {
    Dpi(u32, u32),
    ScreenHeight(u32, u32),
}

static LEVEL_METRICS: Lazy<Mutex<crate::cache::BoundedCache<MetricsKey, LevelMetrics>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(LEVEL_METRICS_MAX_ENTRIES)));

/// Give the font metrics measured for each display scale back, which is what the away timer asks
/// for (see `app::away_flush`): the next card or page measures them again.
pub(crate) fn clear_level_metrics() {
    if let Ok(mut cache) = LEVEL_METRICS.lock() {
        cache.clear();
    }
}

/// Font metrics for one display scale and font scale, taken from GDI once per
/// scale and font size. The ink rows are the rows of a line box the level's
/// bold face fills with ink, measured as drawn rather than as the box is
/// laid out, because a layout that centres a line centres the ink itself.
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
    /// Metrics for a card drawn at a display's own DPI: the audio card's size is a
    /// share of the display's work area and its font follows the display's scale.
    ///
    /// `dpi` is the display's own scale and `font_scale_percent` the configured
    /// text size on top of it. They multiply into one scale, so the glyphs, the
    /// line spacing and the card's margin all grow together.
    pub(crate) fn new(dc: HDC, dpi: u32, font_scale_percent: u32) -> Option<Self> {
        let dpi = dpi.clamp(MIN_DPI, MAX_DPI);
        let font_scale_percent = sanitize_text_font_scale_percent(font_scale_percent);
        let font_scale = font_scale_percent as f32 / 100.0;
        // A preview is still a preview: past this the config is asking for a
        // handful of characters per screen, which GDI font sizes stop being
        // useful for.
        let scale = (dpi as f32 / 96.0 * font_scale).clamp(MIN_SCALE, MAX_SCALE);

        Self::measured(dc, MetricsKey::Dpi(dpi, font_scale_percent), scale)
    }

    /// Metrics for a page of text, whose glyphs are a share of the display's own
    /// pixel height rather than of its DPI: `screen_height` is the full height of
    /// the monitor in machine pixels and `font_scale_percent` is the tray's
    /// **Text → Font Size** row.
    ///
    /// The percentage is anchored at [`TEXT_FONT_REFERENCE_HEIGHT`] (1080 pixels),
    /// so `125%` is the same fraction of the screen on every monitor whatever
    /// Windows scaling each one runs at — the taller display gets more pixels for
    /// its glyphs, never a larger share of the page. Glyphs, line spacing and the
    /// page margin still grow together from that one scale.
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

    /// Room the scrollbar and its margin take from the right edge of the text.
    pub(crate) fn scrollbar_space(&self) -> i32 {
        scaled(SCROLLBAR_WIDTH_PIXELS + SCROLLBAR_MARGIN_PIXELS, self.scale)
    }

    pub(crate) fn scrollbar_width(&self) -> i32 {
        scaled(SCROLLBAR_WIDTH_PIXELS, self.scale).max(1)
    }
}

/// The five levels at `scale`, from the cache when this display scale (or screen
/// height) and font size have been measured before.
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

/// Measure the five size levels against `dc`, leaving no font behind: each
/// level is created, asked for its advance and line height, and deleted
/// again, and each level's bold face is asked where its ink stands.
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

            // The advance of one character is the whole measurement a fixed
            // pitch face needs.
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

/// The rows of a line box that a level's bold face fills with ink: where
/// the ink of its tallest glyphs — a capital and an ascender — begins and
/// ends, counted from the line's own top. The box around ink is not the
/// ink: the leading above the glyphs and the room the descent leaves
/// below the baseline are not ink, and a layout that centres a line
/// centres the ink itself. The ink is measured as it is drawn, by
/// rendering the glyphs into a bitmap and scanning the rows they stand
/// in, because the face's own metrics say where the box is, not where
/// the ink stands in it. The bold face is the one measured, because the
/// name line a layout centres is the bold face of its level.
fn bold_ink_band(level: u8, scale: f32, advance: i32, line_height: i32) -> Option<(i32, i32)> {
    // A capital and an ascender: the tallest glyphs a line stands in.
    let sample = [b'H' as u16, b'l' as u16];
    let width = advance * sample.len() as i32 + 2;
    // The sample is drawn a line's own height into the bitmap, so its
    // ink stands well inside it whatever the face does above its box.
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
        // The bitmap's own bits are nothing until the glyphs stand
        // in them, so they are cleared to black first: the ink is
        // told apart from the page by being white.
        let stride = width as usize * 4;
        std::ptr::write_bytes(surface.bits, 0, stride * height as usize);

        let previous_font = SelectObject(surface.dc, font);
        // Only the glyphs' own ink is asked about, so nothing
        // under them is painted.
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

/// A memory DC with a top-down 32-bit DIB section selected into it: the surface
/// GDI draws a preview page on before it is read back as a frame.
pub(crate) struct DibSurface {
    pub(crate) dc: HDC,
    bitmap: HBITMAP,
    previous_bitmap: HGDIOBJ,
    bits: *mut u8,
    pub(crate) width: u32,
    pub(crate) height: u32,
}

impl DibSurface {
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

    /// The painted surface as BGRA. GDI writes color but not alpha, so the alpha
    /// byte is forced opaque here: a page is a page, and the layers above it
    /// composite it as one.
    pub(crate) fn pixels(&self) -> Vec<u8> {
        let length = self.width as usize * self.height as usize * 4;
        let mut pixels = unsafe { std::slice::from_raw_parts(self.bits, length) }.to_vec();
        // Two pixels at a time, because a pixel is four bytes and the alpha is one of them: what is
        // OR-ed in is two alphas in the two words' own places, so the bytes a pixel is made of are
        // never shifted — the same operation on a little-endian machine and a big-endian one. GDI
        // leaves the alpha alone where it draws text over the page colour and writes zero into the
        // inside of a ClearType glyph, which is why every pixel is said to be there rather than
        // trusted. The byte loop this was cost 1.1 ms of a screenful's 6.8, on every frame of every
        // hover.
        let alpha = u64::from_ne_bytes([0, 0, 0, 255, 0, 0, 0, 255]);
        let pairs = length / 8;
        let words =
            unsafe { std::slice::from_raw_parts_mut(pixels.as_mut_ptr() as *mut u64, pairs) };
        for word in words.iter_mut() {
            *word |= alpha;
        }
        if !length.is_multiple_of(8) {
            for pixel in pixels[length - 4..].as_chunks_mut::<4>().0 {
                pixel[3] = 255;
            }
        }
        pixels
    }

    pub(crate) fn bits(&self) -> *mut u8 {
        self.bits
    }

    /// The bitmap itself, for a caller that has to hand the surface to something other than a
    /// device context — an image list takes a bitmap rather than a DC to read an icon out of.
    ///
    /// It is borrowed and not given away: the surface still owns it, and deletes it when it goes.
    pub(crate) fn bitmap(&self) -> HBITMAP {
        self.bitmap
    }
}

impl Drop for DibSurface {
    fn drop(&mut self) {
        unsafe {
            let _ = SelectObject(self.dc, self.previous_bitmap);
            let _ = DeleteObject(self.bitmap);
            let _ = DeleteDC(self.dc);
        }
    }
}

/// Fonts are created per style and size, once per paint, and deleted with this
/// holder. The DC is handed back its original object before they go.
pub(crate) struct FontCache {
    fonts: Vec<(TextStyleKey, HFONT)>,
}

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

fn colorref(color: [u8; 3]) -> COLORREF {
    COLORREF(color[0] as u32 | ((color[1] as u32) << 8) | ((color[2] as u32) << 16))
}

/// Draw one piece of a run into `rect`, filling that rectangle with its
/// background as it goes, so a piece of a selected run carries the highlight
/// instead of the page. The text starts at `origin` and is clipped to `rect`:
/// a run's box is the room it was given, and nothing of it has any business
/// outside. The two are one corner for every run of this app but one — the name
/// of a sound's card, which is drawn whole under a box that does not move while
/// its own origin does (see `audio_preview`).
///
/// `advances` is the width of each character where the face draws them at widths of its own — a
/// Chinese glyph is drawn out of a font the system links in — and the text is then placed at the
/// columns the run was laid out with rather than at the ones this piece happens to ask for on its
/// own: a piece is a run cut at a mark, and GDI lays a piece out from its first character, which is
/// a column or two away from where the whole run had it (see `character_advances`). Nothing is
/// passed for a run of a fixed-pitch face's own glyphs, which GDI places where it always did.
#[allow(clippy::too_many_arguments)] // The piece, its box, its two inks and its columns are one drawing.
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

    // `lpDx` is one entry per UTF-16 code unit, so a character outside the basic plane carries its
    // own width on its first unit and nothing on the second.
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

/// Draws runs onto one surface, selecting each run's font as the style changes
/// and putting the surface's own object back when it is dropped — so the fonts
/// can be deleted without a DC still using one.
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

    /// Draw a run of text from `origin` into `rect`, with its own background,
    /// which is also what fills the part of the rectangle the glyphs do not
    /// reach. The origin is the rectangle's own corner for a run that is drawn
    /// where it belongs, and left of it for one that is being scrolled under its
    /// box (see `paint_run`).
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

    /// `draw` with the columns the run's characters were laid out at, for a piece whose glyphs the
    /// face would otherwise place at widths of its own (see `paint_run`).
    #[allow(clippy::too_many_arguments)] // The piece, its box, its two inks and its columns are one drawing.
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

    /// Forget which face this painter last put on the surface's DC.
    ///
    /// The DC is one object shared by every painter drawing the same surface, so a face another
    /// painter selected is this one's cache gone: a painter that does not own the DC alone has to
    /// say so rather than trust what it last selected.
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

    // A row at a time, as words: the surface is BGRA and one pixel is one `u32`, so the four bytes a
    // pixel carries are one value and a row is a `fill` rather than four stores per pixel. The byte
    // loop this was took 5.0 ms of a screenful's 6.8 ms — a page scrolled a line, and every frame of
    // a hover, paid it for a colour that is not the surface's own.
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

        // Low-contrast text on light/dark backgrounds is pulled to readable contrast.
        let on_light = readable([240, 240, 240], [255, 255, 255]);
        assert!((luminance(on_light) - luminance([255, 255, 255])).abs() >= 0.45);

        let on_dark = readable([20, 20, 20], [10, 10, 10]);
        assert!((luminance(on_dark) - luminance([10, 10, 10])).abs() >= 0.45);
    }

    #[test]
    fn contrast_ratio_and_readable_contrast_meet_the_wcag_floor() {
        assert!((contrast_ratio([0, 0, 0], [255, 255, 255]) - 21.0).abs() < 0.01);
        assert!((contrast_ratio([50, 60, 70], [50, 60, 70]) - 1.0).abs() < 1e-6);

        // Atom One Light's numbers' ink is under the floor on its own page and is pulled toward
        // black until it clears it, keeping its own hue rather than turning into plain black.
        let page = [250, 250, 250];
        let number = [152, 104, 1];
        assert!(contrast_ratio(number, page) < 5.5);
        let readable = readable_contrast(number, page, 5.5);
        assert!(contrast_ratio(readable, page) >= 5.5 - 1e-3);
        assert_ne!(readable, number);
        assert_ne!(readable, [0, 0, 0], "the hue is kept rather than blackened");

        // One Dark Pro's numbers' ink already clears the floor and is returned as it is.
        let dark_page = [40, 44, 52];
        let dark_number = [209, 154, 102];
        assert!(contrast_ratio(dark_number, dark_page) >= 5.5);
        assert_eq!(readable_contrast(dark_number, dark_page, 5.5), dark_number);
    }

    /// A page of text's font size is a share of the display's own height rather than of
    /// its DPI: the same percentage takes the same share of a 1440p screen and a 4K one,
    /// with the 4K display drawing more pixels for it. At the anchor height (1080) the
    /// text page's metrics are what 96 DPI always gave, which is what keeps the 100% size
    /// written for a 1080p display meaningful.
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
        assert_eq!(scaled(0, 2.0), 1); // scaled clamps minimum to 1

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
        // Top-left (0,0) is filled BGRA = [0x33, 0x22, 0x11, 0xff]; bottom-right (3,3) stays black (opaque readback).
        assert_eq!(&px[0..4], &[0x33, 0x22, 0x11, 0xff]);
        assert_eq!(&px[px.len() - 4..], &[0, 0, 0, 255]);
    }

    /// The away flush gives every memo and surface text painting keeps between hovers back: the
    /// level metrics and the 1x1 measure surface are rebuilt lazily by the next paint.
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
