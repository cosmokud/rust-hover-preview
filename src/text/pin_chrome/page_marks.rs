//! Pinned text-page chrome: the caret bar (`paint_text_caret`) and the caption's read-only pill
//! (`paint_read_only_pill`).
//!
//! Caret is drawn over the composited band, not into the frame: a selection is text-backed colour
//! belonging to the frame, while the caret blinks at the system interval
//! (`src/ui/preview_window/text_find.rs::caret_blink`: `GetCaretBlinkTime`, 530 ms fallback), so
//! repainting a whole page frame per phase is avoided by drawing one bar into the band from
//! `src/text/text_preview/frame.rs::caret_rect` and
//! `src/ui/preview_window/text_caret.rs::caret_mark`.
//!
//! Read-only pill belongs to the caption: pinned media carrying `text_state` (text page / archive
//! listing; `src/ui/preview_window/paint.rs::pinned_read_only`) is view-only — no keystroke reaches
//! the file (`src/ui/preview_window/text_caret.rs` module doc). Pill = capsule wash + accent
//! hairline + hand-drawn padlock (rounded-rect body + `stroke_top_arc` shackle) + localized
//! `pin.page.read_only` (en-US "Read only"); stroke matches caption glyphs
//! (`GLYPH_STROKE_PIXELS * scale`).

use super::primitives::{
    caption_style, fill_box, fill_round_rect, stroke_round_rect, stroke_top_arc, surface_pixels,
    ChromePalette, DpiScale, GdiTextMeasurer, TextMeasurer, GLYPH_STROKE_PIXELS,
};
use crate::text::text_paint::{self, DibSurface};
use windows::Win32::Foundation::RECT;

/// Caret bar width in logical pixels (scaled by `DpiScale::factor` via `text_paint::scaled`,
/// which floors at 1 physical px): a 1 logical px hairline.
const CARET_PIXELS: f32 = 1.0;

/// Fraction of the painted line height the caret bar occupies (`0.82`); the remaining 18% is split
/// as `inset` above and below so the bar sits inside the line box.
const CARET_HEIGHT_SHARE: f32 = 0.82;

/// Draw the caret bar into `buffer` (over the composited frame, not part of the frame): `rect` is
/// the caret rect in frame coordinates from `text_preview::caret_rect`
/// (`src/text/text_preview/frame.rs::caret_rect`), `origin_y` is the band row the frame's first
/// line lands at (`band_top.max(0)` in `src/ui/preview_window/paint.rs::paint_pin_caret`).
/// CONTRACT: caller passes only a `Some` rect (the caret line is painted in the current frame; an
/// off-screen caret yields `None`). Bar = `rect.left` to `rect.left + stroke`, where
/// `stroke = text_paint::scaled(1, scale)` (min 1 px); `palette.foreground`, coverage 1.0;
/// `fill_box`/`put` clip to the buffer.
/// XREF: `TextPreviewState::scroll_to_show` (`src/ui/preview_window/media_types.rs`) scrolls the
/// page so an off-screen caret comes into view rather than drawing a bar at the frame edge.
pub(crate) fn paint_text_caret(
    buffer: &mut [u8],
    width: i32,
    rect: RECT,
    origin_y: i32,
    palette: &ChromePalette,
    dpi: u32,
) {
    let scale = DpiScale::from_dpi(dpi).factor();
    let stroke = text_paint::scaled(CARET_PIXELS as i32, scale).max(1);

    // Bar spans `rect.top + origin_y + inset .. rect.bottom + origin_y - inset`, where
    // `inset = round(height * (1 - CARET_HEIGHT_SHARE) / 2)`.
    let inset = ((rect.bottom - rect.top) as f32 * (1.0 - CARET_HEIGHT_SHARE) / 2.0).round() as i32;
    let top = rect.top + origin_y + inset;
    let bottom = rect.bottom + origin_y - inset;

    fill_box(
        buffer,
        width,
        RECT {
            left: rect.left,
            top,
            right: rect.left + stroke,
            bottom,
        },
        palette.foreground,
        1.0,
    );
}

/// Read-only pill height in logical pixels (scaled via `text_paint::scaled`), used by
/// `src/text/pin_chrome/caption.rs::caption_text_layout_with` and `read_only_pill_box`. Width is measured
/// (`read_only_pill_width_cached`); lateral gaps are `READ_ONLY_PILL_GAP_PIXELS`.
pub(super) const READ_ONLY_PILL_PIXELS: f32 = 20.0;

/// Logical-pixel gap the pill keeps from the caption buttons; reserved twice (button side + name
/// side) in `src/text/pin_chrome/caption.rs::title_room_beside_pill[_with]` and applied between
/// pill and button edge in `src/text/pin_chrome/caption.rs::caption_text_layout_with` /
/// `read_only_pill_box`.
pub(super) const READ_ONLY_PILL_GAP_PIXELS: f32 = 8.0;

/// Localized pill label from `lang::tr!("pin.page.read_only")` (en-US "Read only"), read on every
/// measure and draw (no cache to invalidate on language change; the label is part of the
/// width-cache key).
fn read_only_words() -> String {
    crate::lang::tr!("pin.page.read_only")
}

thread_local! {
    /// Thread-local pill width cache keyed by `(label, dpi)` (label in the key so a language
    /// change misses), capacity 16. Same keying as `CLOCK_WIDTHS` in
    /// `src/text/pin_chrome/transport.rs` (capacity 128).
    static READ_ONLY_PILL_WIDTHS: std::cell::RefCell<crate::cache::BoundedCache<(String, u32), i32>> =
        std::cell::RefCell::new(crate::cache::BoundedCache::new(16));
}

/// Clear this thread's pill width cache; called from `src/ui/preview_window.rs::clear_idle_caches`
/// (only when `nothing_is_on_screen_here()` passes). Re-measured on the next caption paint.
pub(crate) fn clear_read_only_pill_widths() {
    READ_ONLY_PILL_WIDTHS.with(|cache| {
        if let Ok(mut cache) = cache.try_borrow_mut() {
            cache.clear();
        }
    });
}

/// Measured pill width at `dpi` via `measurer`:
/// `2 * scaled(7) + scaled(9) + scaled(5) + measure_width(caption_style([0, 0, 0]), label, dpi)`
/// (padding * 2 + padlock + gap + text).
pub(super) fn read_only_pill_width_with(measurer: &impl TextMeasurer, dpi: DpiScale) -> i32 {
    let padding = dpi.scaled(7);
    let lock = dpi.scaled(9);
    let gap = dpi.scaled(5);
    let words = measurer.measure_width(&caption_style([0, 0, 0]), &read_only_words(), dpi);

    2 * padding + lock + gap + words
}

/// Cached pill width at `dpi` via `GdiTextMeasurer` (thread-local `READ_ONLY_PILL_WIDTHS`, keyed
/// `(label, dpi)`).
pub(super) fn read_only_pill_width_cached(dpi: DpiScale) -> i32 {
    let key = (read_only_words(), dpi.dpi());
    if let Some(cached) = READ_ONLY_PILL_WIDTHS.with(|cache| cache.borrow_mut().get(&key).copied())
    {
        return cached;
    }
    let width = read_only_pill_width_with(&GdiTextMeasurer, dpi);
    READ_ONLY_PILL_WIDTHS.with(|cache| {
        cache.borrow_mut().insert(key, width);
    });
    width
}

/// Test helper: measure pill width on `surface` at `dpi`.
#[cfg(test)]
pub(super) fn read_only_pill_width(surface: &DibSurface, dpi: u32) -> i32 {
    read_only_pill_width_with(surface, DpiScale::from_dpi(dpi))
}

/// Test helper: pill rect in a caption `width × height` at `dpi`. Right edge = `title_right - gap`
/// (`title_right` = left edge of the leftmost caption button), width =
/// `read_only_pill_width(surface, dpi)`, vertically centred and clamped to the caption rect; may
/// be empty (`right <= left`) when it does not fit. Same arithmetic as the pill branch of
/// `src/text/pin_chrome/caption.rs::caption_text_layout_with` — keep both in sync.
#[cfg(test)]
pub(super) fn read_only_pill_box(
    surface: &DibSurface,
    width: i32,
    height: i32,
    title_right: i32,
    dpi: u32,
) -> RECT {
    let scale = DpiScale::from_dpi(dpi).factor();
    let pill = text_paint::scaled(READ_ONLY_PILL_PIXELS as i32, scale);
    let gap = text_paint::scaled(READ_ONLY_PILL_GAP_PIXELS as i32, scale);
    let right = title_right - gap;
    let left = right - read_only_pill_width(surface, dpi);
    let top = ((height - pill) / 2).max(0);

    RECT {
        left: left.max(0),
        top,
        right: right.min(width),
        bottom: (top + pill).min(height),
    }
}

/// Paint the read-only pill into `surface` over `box_` (no-op if the rect is empty): capsule radius
/// `height / 2`, fill `blend(palette.background, palette.accent, 0.14)`, 1px `palette.accent`
/// outline at 0.55 coverage, hand-drawn padlock and localized label in
/// `caption_style(palette.accent)`.
/// GOTCHA: padlock is primitives (`stroke_round_rect` body + `stroke_top_arc` shackle), not an
/// emoji or icon font (font output varies by machine in size/colour; an icon font would need
/// shipping).
/// CONTRACT: GDI text leaves alpha 0; caller `src/text/pin_chrome/caption.rs::paint_caption` seals
/// the whole strip after this returns, so nothing is sealed here.
pub(super) fn paint_read_only_pill(
    surface: &DibSurface,
    palette: &ChromePalette,
    box_: RECT,
    dpi: u32,
) {
    if box_.right <= box_.left || box_.bottom <= box_.top {
        return;
    }

    let scale = DpiScale::from_dpi(dpi).factor();
    let stroke = (GLYPH_STROKE_PIXELS * scale).max(1.0);
    let radius = (box_.bottom - box_.top) as f32 / 2.0;
    let buffer = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };
    let width = surface.width as i32;

    // Fill = `blend(palette.background, palette.accent, 0.14)`; outline = 1px `palette.accent` at
    // 0.55 coverage (`stroke_round_rect` rounds thickness and floors at 1px).
    let wash = text_paint::blend(palette.background, palette.accent, 0.14);
    fill_round_rect(buffer, width, box_, radius, wash, wash, 1.0);
    stroke_round_rect(buffer, width, box_, radius, 1.0, palette.accent, 0.55);

    // Padlock geometry (all scaled from `scale`): left = `box_.left + scaled(7)`, `lock =
    // scaled(9)`; body = `stroke_round_rect` of width `lock`, height `max(round(lock * 0.52), 2)`,
    // corner `max(body_height * 0.28, 1)`, centred on `middle + 1`; stroke = `(GLYPH_STROKE_PIXELS *
    // scale).max(1.0)`.
    let padding = text_paint::scaled(7, scale);
    let lock = text_paint::scaled(9, scale);
    let left = box_.left + padding;
    let middle = (box_.top + box_.bottom) as f32 / 2.0;
    let body_height = (lock as f32 * 0.52).round().max(2.0);
    let body = RECT {
        left,
        top: (middle + 1.0 - body_height / 2.0) as i32,
        right: left + lock,
        bottom: (middle + 1.0 + body_height / 2.0) as i32,
    };
    let body_radius = (body_height * 0.28).max(1.0);
    stroke_round_rect(
        buffer,
        width,
        body,
        body_radius,
        stroke,
        palette.accent,
        1.0,
    );

    // Shackle: `stroke_top_arc` (upper half ring, open at the bottom), centre
    // `((body.left + body.right) / 2, body.top - r * 0.15)`, radius `r = max(lock * 0.28, 1.5)`.
    let shackle_radius = (lock as f32 * 0.28).max(1.5);
    stroke_top_arc(
        buffer,
        width,
        (
            (body.left + body.right) as f32 / 2.0,
            body.top as f32 - shackle_radius * 0.15,
        ),
        shackle_radius,
        stroke,
        palette.accent,
        1.0,
    );

    // Label: `caption_style(palette.accent)` (caption face) at body cell height
    // (`LEVEL_FONT_PIXELS[BODY_LEVEL]` scaled), left = `box_.left + padding + lock + scaled(5)`,
    // vertically centred.
    let words_left = left + lock + text_paint::scaled(5, scale);
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    let top = ((box_.bottom - box_.top - cell) / 2 + box_.top).max(box_.top);
    let style = caption_style(palette.accent);
    let mut painter = text_paint::RunPainter::new(surface, scale);
    // GOTCHA: `RunPainter::draw` paints its background over the whole rect (not just glyphs), so
    // the run box stops at `box_.right - padding` (min `words_left + 1`); reaching `box_.right`
    // would paint `wash` over the pill's right outline and cap.
    painter.draw(
        &read_only_words(),
        words_left,
        RECT {
            left: words_left,
            top,
            right: (box_.right - padding).max(words_left + 1),
            bottom: (top + cell).min(box_.bottom),
        },
        &style,
        palette.accent,
        wash,
    );
    drop(painter);

    // No alpha seal here: `caption::paint_caption` (`src/text/pin_chrome/caption.rs`) seals the
    // whole strip to 255 after this call.
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn clearing_the_pill_widths_gives_the_measured_pills_back() {
        READ_ONLY_PILL_WIDTHS.with(|cache| {
            cache.borrow_mut().insert(("read only".to_string(), 96), 70);
        });
        assert!(!READ_ONLY_PILL_WIDTHS.with(|cache| cache.borrow().is_empty()));

        clear_read_only_pill_widths();

        assert!(
            READ_ONLY_PILL_WIDTHS.with(|cache| cache.borrow().is_empty()),
            "the thread's measured pill widths are given back"
        );
    }
}
