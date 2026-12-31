//! Pinned transport bar: layout, hit-testing, paint, volume/FPS popups, and shared card glyphs.
//!
//! Strip parts: hold/pause button at start (when `BarShape::interactive || controllable`), seek
//! track, elapsed/total clocks, and one far-end control. Films get the volume button (this app's
//! own level: FFmpeg's player is told a level only by being restarted, so the level is kept here
//! and answered even when the bar is not `interactive`). Pictures that play (`animated`) have no
//! player or sound, so their far end is the FPS button opening `PinFps`'s pace slider instead.
//!
//! `ControlGlyph` names the marks shared with a sound card's row (`paint_card_control`) so card
//! and transport do not duplicate glyph geometry.

use super::primitives::{
    caption_style, clock_text, fill_box, fill_disc, fill_polygon, fill_round_rect, fill_triangle,
    measure_text, paint_time, put, stroke_arc, stroke_round_rect, stroke_segment, surface_pixels,
    ChromePalette, GLYPH_STROKE_PIXELS,
};
use crate::text::text_paint::{self, DibSurface};
use windows::Win32::Foundation::RECT;

/// Volume popup panel width; UNIT: logical px, scaled by DPI in `popup_from_button`.
/// Kept narrow (thumb + collar + ~2 px glass each side) so the panel covers as little picture as
/// possible; the FPS popup reuses the same width and height.
pub(super) const VOLUME_PANEL_WIDTH: i32 = 24;
/// Volume popup panel height; UNIT: logical px. Painters recover popup scale from the built panel
/// height divided by this (`paint_volume_popup`, `paint_fps_popup`, `volume_popup_bounds`).
/// `pub(super)` so `src/text/pin_chrome/tests/transport.rs` asserts the built panel height against
/// the same constant `popup_from_button` scales.
pub(super) const VOLUME_PANEL_HEIGHT: i32 = 98;
/// Gap above and below the pace figure at the top of the FPS popup; UNIT: logical px (see
/// `fps_popup_text_rect` and the `top_inset_extra` computed in `fps_popup_from_button`).
pub(super) const FPS_PANEL_TEXT_GAP: i32 = 6;
/// Groove inset from the panel's top and bottom ends; UNIT: logical px, clamped to
/// `((panel height) - 8) / 2` and at least 1. Reserves room for thumb + collar so level 0 and 100
/// draw whole.
const VOLUME_PANEL_INSET: i32 = 14;
/// Gap between the popup panel's bottom edge and the button's top edge; UNIT: logical px.
pub(super) const VOLUME_PANEL_GAP: i32 = 8;
/// Panel corner radius; UNIT: logical px, multiplied by the popup scale (`panel_height /
/// VOLUME_PANEL_HEIGHT`), floor 1.0.
const VOLUME_PANEL_RADIUS: f32 = 9.0;
/// Groove width; UNIT: logical px scaled by the popup scale, floor 2.
const VOLUME_TRACK_WIDTH: i32 = 6;
/// Wash chip corner radius for the volume and FPS buttons; UNIT: logical px, DPI-scaled.
/// Chip shape (not the square strip box) marks the button as a control the hand returns to.
const VOLUME_BUTTON_RADIUS: i32 = 7;
/// Knob radius on volume and FPS grooves; UNIT: logical px scaled by popup scale (not DPI).
pub(super) const VOLUME_THUMB_RADIUS: f32 = 8.0;
/// Radial thickness of the panel-colour collar disc drawn under the knob (collar radius = thumb +
/// this); UNIT: logical px scaled by popup scale. Keeps the knob legible over the accent fill.
pub(super) const VOLUME_COLLAR_PIXELS: f32 = 1.5;

/// Regions of a transport bar a pointer can hit (see `transport_part_at`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum TransportPart {
    /// Play/pause (or hold/release on a picture that plays) button.
    Play,
    /// Seek track; dragged to scrub.
    Seek,
    /// Volume popup button at the far end; this app's own control, present only when `!animated`
    /// (see `transport_layout`). Answered even on a non-`interactive` bar.
    Volume,
    /// FPS popup button at the far end; this app's own control, present only when `animated` (see
    /// `src/ui/preview_window/pin_model.rs::PinFps`).
    Fps,
}

/// Transport bar part rects; UNIT: pixel coordinates of the bar's own surface/strip.
pub(crate) struct TransportLayout {
    pub(crate) play: RECT,
    pub(crate) bar: RECT,
    /// Elapsed clock box before the track; width is `clock_width`, and `paint_time` right-aligns
    /// the run 1 px off the box's right edge.
    pub(crate) elapsed: RECT,
    pub(crate) total: RECT,
    /// Volume button box at the far end; zero width (`right == left == last.left`) on `animated`
    /// bars, which carry the FPS button instead.
    pub(crate) volume: RECT,
    /// FPS button box at the far end; same square as the volume button; zero width on
    /// non-`animated` bars.
    pub(crate) fps: RECT,
}

/// Measured width of a clock string at `dpi`; UNIT: physical px.
///
/// Measured with `GdiTextMeasurer` + `caption_style` (same face/size as `paint_time`) plus
/// `scaled(1, scale)` spare px; falls back to `estimated_clock_width` when measurement returns 0
/// (scratch surface creation failed). Cached per thread in `CLOCK_WIDTHS` keyed by `(text, dpi)`
/// because every bar repaint and drag move asks for it.
pub(crate) fn clock_width(seconds: Option<f64>, dpi: u32) -> i32 {
    let text = clock_text(seconds);
    let dpi_scale = super::primitives::DpiScale::from_dpi(dpi);
    let scale = dpi_scale.factor();

    if let Some(held) = CLOCK_WIDTHS.with(|widths| {
        widths
            .borrow_mut()
            .get(&(text.clone(), dpi_scale.dpi()))
            .copied()
    }) {
        return held;
    }

    let style = caption_style([255, 255, 255]);
    let columns = super::primitives::TextMeasurer::measure_width(
        &super::primitives::GdiTextMeasurer,
        &style,
        &text,
        dpi_scale,
    );

    // +1 px spare: `paint_time` right-aligns the run, so an under-measured box clips leading digits
    // rather than overflowing.
    let width = if columns > 0 {
        columns + text_paint::scaled(1, scale)
    } else {
        estimated_clock_width(&text, scale)
    };

    CLOCK_WIDTHS.with(|widths| {
        widths.borrow_mut().insert((text, dpi_scale.dpi()), width);
    });

    width
}

/// Capacity of the per-thread `CLOCK_WIDTHS` cache.
const CLOCK_WIDTHS_MAX_ENTRIES: usize = 128;

thread_local! {
    static CLOCK_WIDTHS: std::cell::RefCell<crate::cache::BoundedCache<(String, u32), i32>> =
        std::cell::RefCell::new(crate::cache::BoundedCache::new(CLOCK_WIDTHS_MAX_ENTRIES));
}

/// Clears this thread's `CLOCK_WIDTHS` cache; called from
/// `src/ui/preview_window.rs::clear_idle_caches` when nothing is on screen. No-op if borrowed.
pub(crate) fn clear_clock_widths() {
    CLOCK_WIDTHS.with(|widths| {
        if let Ok(mut widths) = widths.try_borrow_mut() {
            widths.clear();
        }
    });
}

/// Fallback clock width from fixed per-character advances; UNIT: logical px, `':' => 3`,
/// `'-' => 4`, other => 6; `(sum + 2) * scale` rounded, floor `scaled(8, scale)`.
fn estimated_clock_width(text: &str, scale: f32) -> i32 {
    let mut pixels = 0.0f32;
    for character in text.chars() {
        pixels += match character {
            ':' => 3.0,
            '-' => 4.0,
            _ => 6.0,
        };
    }

    (((pixels + 2.0) * scale).round() as i32).max(text_paint::scaled(8, scale))
}

/// Gap between adjacent transport parts; UNIT: physical px = `scaled(10, scale) / 2`, floor 2.
pub(super) fn strip_gap(scale: f32) -> i32 {
    (text_paint::scaled(10, scale) / 2).max(2)
}

/// Geometry and mode of one transport bar, shared by layout, hit-testing, popup placement and
/// paint so every caller measures the same bar (pressed track == drawn track).
#[derive(Clone, Copy)]
pub(crate) struct BarShape {
    pub(crate) width: i32,
    pub(crate) height: i32,
    pub(crate) dpi: u32,
    /// Whether a player behind the bar can be driven: media engine answers pause/position, FFmpeg's
    /// player takes posted keys (see `TransportState::interactive`).
    pub(crate) interactive: bool,
    /// True for a picture that plays (GIF/APNG/animated WebP): far end is the FPS button, no player.
    pub(crate) animated: bool,
    /// True when the start button is this app's own hold/release (pictures that play); no player
    /// behind the bar (see `TransportState::controllable`).
    pub(crate) controllable: bool,
    /// Width reserved for the clock before the track (see `clock_width`).
    pub(crate) clock: i32,
}

impl BarShape {
    /// Layout of this bar (delegates to `transport_layout`).
    pub(crate) fn layout(&self) -> TransportLayout {
        transport_layout(*self)
    }
}

/// Computes part rects for `shape`; UNIT: bar/strip pixel coordinates.
///
/// Start-button room is reserved only when `interactive || controllable`; otherwise clocks and
/// track start at the strip padding. The far-end box (`last`) is always reserved: on `animated`
/// bars it belongs to `fps`, otherwise to `volume` (the other gets a zero-width box at `last.left`).
pub(crate) fn transport_layout(shape: BarShape) -> TransportLayout {
    let BarShape {
        width,
        height,
        dpi,
        interactive,
        animated,
        controllable,
        clock,
    } = shape;
    // Room for one start button: player's pause or this app's hold.
    let button = interactive || controllable;
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let padding = text_paint::scaled(10, scale);
    let play_side = (height - text_paint::scaled(8, scale)).clamp(8, height.max(8));
    // Clock box never collapses to zero: a zero box would lay the track over the digits.
    let label = clock.max(text_paint::scaled(8, scale));
    let gap = strip_gap(scale);

    let play = RECT {
        left: padding,
        top: (height - play_side) / 2,
        right: padding + play_side,
        bottom: (height + play_side) / 2,
    };
    // Far end box anchored to the right padding, always reserved: it is this app's own control,
    // not the player's.
    let last = RECT {
        left: (width - padding - play_side).max(padding),
        top: (height - play_side) / 2,
        right: (width - padding).max(padding),
        bottom: (height + play_side) / 2,
    };
    let nothing = RECT {
        left: last.left,
        top: last.top,
        right: last.left,
        bottom: last.bottom,
    };
    // Single far-end control: pace on `animated` bars, level otherwise.
    let (volume, fps) = if animated {
        (nothing, last)
    } else {
        (last, nothing)
    };
    let content_left = if button { play.right + gap } else { padding };
    let elapsed = RECT {
        left: content_left,
        top: 0,
        right: content_left + label,
        bottom: height,
    };
    let controls_left = if animated { fps.left } else { volume.left };
    let total = RECT {
        left: (controls_left - gap - label).max(elapsed.right),
        top: 0,
        right: (controls_left - gap).max(elapsed.right),
        bottom: height,
    };
    let bar_height = text_paint::scaled(4, scale).clamp(2, height.max(2));
    let bar = RECT {
        left: elapsed.right + gap,
        top: (height - bar_height) / 2,
        right: (total.left - gap).max(elapsed.right + gap),
        bottom: (height + bar_height) / 2,
    };

    TransportLayout {
        play,
        bar,
        elapsed,
        total,
        volume,
        fps,
    }
}

/// Hit-tests `(x, y)` in the bar's own coordinates.
///
/// ORDER: far-end controls are tested first, before the
/// `!interactive && !animated && !controllable` early return, so the volume button still answers
/// on a read-out bar. Play requires `interactive || controllable`; seek is a band of
/// `scaled(10).max(6)` px above and below the track.
pub(crate) fn transport_part_at(shape: BarShape, x: i32, y: i32) -> Option<TransportPart> {
    let BarShape {
        dpi,
        interactive,
        animated,
        controllable,
        ..
    } = shape;
    let layout = shape.layout();
    let inside = |rect: RECT| x >= rect.left && x < rect.right && y >= rect.top && y < rect.bottom;

    if !animated && inside(layout.volume) {
        return Some(TransportPart::Volume);
    }
    // FPS button is this app's own control and answers even with no player behind the bar.
    if animated && inside(layout.fps) {
        return Some(TransportPart::Fps);
    }

    // Read-out bar: no start button and no track to hit.
    if !interactive && !animated && !controllable {
        return None;
    }

    if (interactive || controllable) && inside(layout.play) {
        return Some(TransportPart::Play);
    }
    // Track is a thin line: drag target extends `reach` px above and below it.
    let reach = super::primitives::DpiScale::from_dpi(dpi).scaled(10).max(6);
    if y >= layout.bar.top - reach
        && y < layout.bar.bottom + reach
        && x >= layout.bar.left
        && x < layout.bar.right
    {
        return Some(TransportPart::Seek);
    }

    None
}

/// Popup panel and groove rects; UNIT: window pixel coordinates. Shared by volume and FPS popups.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct VolumePopup {
    pub(crate) panel: RECT,
    pub(crate) track: RECT,
}

/// Test-only helper: places the volume popup from the strip's geometry by shifting the bar's own
/// `volume` box down by `strip_top` (see `volume_popup_from_button`).
#[cfg(test)]
pub(crate) fn volume_popup_layout(
    width: i32,
    strip_top: i32,
    strip_height: i32,
    dpi: u32,
    clock: i32,
) -> VolumePopup {
    // Same bar layout as paint; move the strip-local button box into window coordinates.
    let in_strip = transport_layout(BarShape {
        width,
        height: strip_height,
        dpi,
        interactive: true,
        animated: false,
        controllable: false,
        clock,
    })
    .volume;
    let button = RECT {
        top: in_strip.top + strip_top,
        bottom: in_strip.bottom + strip_top,
        ..in_strip
    };

    volume_popup_from_button(button, width, dpi)
}

/// Volume popup placed from a button rect in window coordinates; shared by the transport bar and a
/// sound card's own volume button (`src/ui/preview_window/pin_input.rs::pinned_audio_volume_popup`,
/// `src/text/audio_preview/card.rs::CardControl::Volume`).
pub(crate) fn volume_popup_from_button(button: RECT, width: i32, dpi: u32) -> VolumePopup {
    popup_from_button(button, width, dpi, VOLUME_PANEL_WIDTH, 0)
}

/// FPS popup placed from the FPS button rect; same panel width as the volume popup.
///
/// Extra top inset = `2 * gap + cell - VOLUME_PANEL_INSET` px so the groove starts below
/// `fps_popup_text_rect`'s figure (gap, figure cell, gap); clamped by `popup_from_button`.
pub(crate) fn fps_popup_from_button(button: RECT, width: i32, dpi: u32) -> VolumePopup {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let gap = text_paint::scaled(FPS_PANEL_TEXT_GAP, scale).max(1);
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    )
    .max(1);
    let inset = text_paint::scaled(VOLUME_PANEL_INSET, scale);

    popup_from_button(
        button,
        width,
        dpi,
        VOLUME_PANEL_WIDTH,
        (gap * 2 + cell - inset).max(0),
    )
}

/// Places the popup above `button` in a window `width` px wide.
///
/// `top_inset_extra` pushes the groove's top down (clamped so the groove stays at the plain inset);
/// the bottom inset stays fixed, shortening the groove instead of moving it.
/// CONTRACT: horizontal extent stays inside `0..=width` for any `width >= 0`: the panel is
/// centered on the button and clamped, and a window narrower than the panel shrinks the panel to
/// the window width (`panel_width.min(width.max(0))`) so `right` never passes `width`; the groove
/// is likewise never wider than the panel.
fn popup_from_button(
    button: RECT,
    width: i32,
    dpi: u32,
    panel_width_in: i32,
    top_inset_extra: i32,
) -> VolumePopup {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();

    let panel_width = text_paint::scaled(panel_width_in, scale).max(8);
    let panel_height = text_paint::scaled(VOLUME_PANEL_HEIGHT, scale).max(8);
    let gap = text_paint::scaled(VOLUME_PANEL_GAP, scale).max(1);

    // Panel centered on the button's midpoint, then clamped to the window: a narrow window pins the
    // panel to its edge instead of letting it hang off-screen. A window narrower than the panel
    // shrinks the panel to `width` (`width.max(0)` keeps a zero-width window non-negative), so
    // `left == 0` and `right == width` rather than `left + panel_width > width`.
    let center = (button.left + button.right) / 2;
    let panel_width = panel_width.min(width.max(0));
    let left = (center - panel_width / 2).clamp(0, width.saturating_sub(panel_width).max(0));
    let right = left + panel_width;
    // Panel sits `gap` px above the button (never over it) and clamps to the window top via
    // `.max(panel_height)`.
    let bottom = (button.top - gap).max(panel_height);
    let panel = RECT {
        left,
        top: bottom - panel_height,
        right,
        bottom,
    };

    // Groove: inset from panel ends by `inset`, at least 8 px tall, and at most the panel's own
    // width so a window shrunk below the panel keeps the groove inside it.
    let track_width = text_paint::scaled(VOLUME_TRACK_WIDTH, scale)
        .max(2)
        .min(panel.right - panel.left);
    let inset = text_paint::scaled(VOLUME_PANEL_INSET, scale)
        .min(((panel.bottom - panel.top) - 8) / 2)
        .max(1);
    let center = (panel.left + panel.right) / 2;
    // Floor keeps the groove at least 8 px tall regardless of `top_inset_extra`.
    let top = (panel.top + inset + top_inset_extra)
        .max(panel.top + inset)
        .min(panel.bottom - inset - 8);
    let track = RECT {
        left: center - track_width / 2,
        top,
        right: center - track_width / 2 + track_width,
        bottom: panel.bottom - inset,
    };

    VolumePopup { panel, track }
}

/// Paint footprint of a popup in window coordinates: panel + `round(2 * scale)` shadow below +
/// `round(1 * scale)` antialias margin, clamped to `(width, height)`. Callers sizing the popup's
/// own layered strip use this (see `src/ui/preview_window/pin_chrome_strips.rs` and
/// `paint_volume_popup`).
pub(crate) fn volume_popup_bounds(popup: &VolumePopup, width: i32, height: i32) -> RECT {
    let panel_height = (popup.panel.bottom - popup.panel.top).max(1) as f32;
    let scale = panel_height / VOLUME_PANEL_HEIGHT as f32;
    let shadow = (2.0 * scale).round().max(1.0) as i32;
    let margin = (1.0 * scale).round().max(1.0) as i32;

    RECT {
        left: (popup.panel.left - margin).clamp(0, width),
        top: (popup.panel.top - margin).clamp(0, height),
        right: (popup.panel.right + margin).clamp(0, width),
        bottom: (popup.panel.bottom + shadow + margin).clamp(0, height),
    }
}

/// Volume share at window row `y` along `track`; CONTRACT: 0.0 at/below `track.bottom`, 1.0 at/above
/// `track.top` (clamped `0.0..=1.0`); span floored at 1 px.
pub(crate) fn volume_share_at(y: i32, track: RECT) -> f64 {
    let span = (track.bottom - track.top).max(1) as f64;
    ((track.bottom - y) as f64 / span).clamp(0.0, 1.0)
}

/// FPS value at window row `y` along `track`; CONTRACT: `1` at/below `track.bottom`, `max` at/above
/// `track.top` (rounded, clamped `1..=max.max(1)`). Pace has no zero; callers pass the configured
/// ceiling (`src/ui/preview_window/engine_render.rs::current_animated_fps_max`, i.e.
/// `animated_fps_max`).
pub(crate) fn fps_at(y: i32, track: RECT, max: u32) -> u32 {
    let span = (track.bottom - track.top).max(1) as f64;
    let share = ((track.bottom - y) as f64 / span).clamp(0.0, 1.0);
    let top = max.max(1) as f64;
    ((1.0 + share * (top - 1.0)).round() as u32).clamp(1, max.max(1))
}

/// Window row of the FPS knob for `fps` on `track`; inverse of `fps_at` between `1` (bottom) and
/// `max` (top).
pub(crate) fn fps_thumb_row(track: RECT, fps: u32, max: u32) -> i32 {
    let top = max.max(1) as f64;
    let share = ((fps.clamp(1, max.max(1)) as f64 - 1.0) / (top - 1.0)).clamp(0.0, 1.0);
    let span = (track.bottom - track.top).max(1) as f64;
    track.bottom - (span * share).round() as i32
}

/// Window row of the volume knob; `0` -> `track.bottom`, `100` -> `track.top` (clamped).
pub(crate) fn volume_thumb_row(track: RECT, volume: u32) -> i32 {
    let share = volume.min(100) as f64 / 100.0;
    let span = (track.bottom - track.top).max(1) as f64;
    track.bottom - (span * share).round() as i32
}

/// Track span in columns: `bar.right - bar.left - 1`, floor 1.
///
/// A bar of `n` columns spans `n - 1` steps between first and last column; dividing by the full
/// width would leave the last column short of share 1.0 (see
/// `src/text/pin_chrome/tests/transport.rs::a_press_puts_the_thumb_under_the_hand_wherever_it_landed`).
fn bar_span(bar: RECT) -> i32 {
    (bar.right - bar.left - 1).max(1)
}

/// File share at column `x` on the bar; CONTRACT: 0.0 at/before `bar.left`, 1.0 at/after
/// `bar.right - 1` (see `bar_span`).
///
/// Builds its layout from `shape`'s own height: `paint_transport` sizes the start button and track
/// from the strip height, so a layout at another height reads a different track and the thumb
/// drifts from the pointer at both ends (see
/// `src/text/pin_chrome/tests/transport.rs::a_press_puts_the_thumb_under_the_hand_wherever_it_landed`).
pub(crate) fn transport_share_at(shape: BarShape, x: i32) -> f64 {
    let layout = shape.layout();
    // Measured from first column to last column (see `bar_span`).
    let span = f64::from(bar_span(layout.bar));

    ((x - layout.bar.left) as f64 / span).clamp(0.0, 1.0)
}

/// Inputs `paint_transport` and `transport_layout` draw a bar from.
pub(crate) struct TransportState {
    /// Whether the player behind the bar can be driven at all.
    ///
    /// Media engine is asked (pause/position); FFmpeg's player is posted keys, and a seek ends and
    /// restarts the player (`src/ui/preview_window/pin_playback.rs::seek_pinned_playback`). Kinds
    /// with no drivable player get no bar buttons (see
    /// `src/ui/preview_window/pin_model.rs::pin_transport_live`).
    pub(crate) interactive: bool,
    /// Whether playback is running; selects play vs pause glyph.
    pub(crate) playing: bool,
    /// Playhead position and total length (seconds); `duration == None` hides the thumb, missing
    /// values draw an empty bar.
    pub(crate) position: Option<f64>,
    pub(crate) duration: Option<f64>,
    pub(crate) hovered: Option<TransportPart>,
    pub(crate) pressed: Option<TransportPart>,
    /// Per-window volume level (`0..=100`) and whether its popup is open; button shows a crossed
    /// speaker at 0 and a pressed wash while open (see `paint_volume_button`).
    pub(crate) volume: u32,
    pub(crate) volume_open: bool,
    /// True for a picture that plays (frames seek, FPS button at far end); see `is_played_picture`.
    pub(crate) animated: bool,
    /// True when the start button drives this app's hold on the frame (pictures that play; see
    /// `BarShape::controllable`).
    pub(crate) controllable: bool,
    /// Whether the FPS popup is open; button stays pressed-washed while open.
    pub(crate) fps_open: bool,
    /// `(frame, total)` under the pointer during a track drag on a picture that plays; drawn over
    /// the track start (see `paint_frame_count` and
    /// `src/ui/preview_window/pin_playback.rs::pin_frame_share`).
    pub(crate) frames: Option<(usize, usize)>,
}

/// Paints the whole transport strip: background, hairline, start button, far-end button, track
/// fill, frame count, thumb, clocks, and alpha seal.
pub(crate) fn paint_transport(
    surface: &DibSurface,
    palette: &ChromePalette,
    state: &TransportState,
    dpi: u32,
) {
    let width = surface.width as i32;
    let height = surface.height as i32;
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let layout = transport_layout(BarShape {
        width,
        height,
        dpi,
        interactive: state.interactive,
        animated: state.animated,
        controllable: state.controllable,
        clock: clock_width(state.duration, dpi),
    });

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

    // Top hairline matches the caption's bottom hairline; the pair frames the media band.
    text_paint::fill_rect(
        surface,
        RECT {
            left: 0,
            top: 0,
            right: width,
            bottom: 1,
        },
        palette.hover(0.18),
    );

    // Start button only when it does something: player behind bar or app-controlled hold.
    if state.interactive || state.controllable {
        paint_play_button(surface, palette, state, layout.play, scale);
    }

    // Volume button draws on every non-animated bar regardless of `interactive`: the level is this
    // app's own and both engines get it (FFmpeg on restart). Animated bars draw the FPS button.
    if !state.animated {
        paint_volume_button(surface, palette, state, layout.volume, scale);
    }

    // FPS button on animated bars (this app's own pace control).
    if state.animated {
        paint_fps_button(surface, palette, state, layout.fps, scale);
    }

    // Track fill: played portion from `bar.left` to the thumb.
    let filled = match (state.position, state.duration) {
        (Some(position), Some(duration)) if duration > 0.0 => {
            position.clamp(0.0, duration) / duration
        }
        _ => 0.0,
    };
    let thumb = layout.bar.left + (f64::from(bar_span(layout.bar)) * filled).round() as i32;

    {
        let buffer = unsafe {
            std::slice::from_raw_parts_mut(
                surface_pixels(surface),
                surface.width as usize * surface.height as usize * 4,
            )
        };

        fill_box(buffer, width, layout.bar, palette.hover(0.28), 1.0);
        fill_box(
            buffer,
            width,
            RECT {
                left: layout.bar.left,
                top: layout.bar.top,
                right: thumb.max(layout.bar.left),
                bottom: layout.bar.bottom,
            },
            palette.accent,
            1.0,
        );
    }

    // Frame count reads out an active drag only: drawn over the track start so no permanent gap sits
    // between clock and track (see `paint_frame_count`).
    if let Some((frame, total)) = state.frames {
        paint_frame_count(
            surface,
            palette,
            (frame, total),
            RECT {
                left: layout.bar.left,
                top: 0,
                right: layout.bar.right,
                bottom: height,
            },
            thumb,
            scale,
        );
    }

    {
        let buffer = unsafe {
            std::slice::from_raw_parts_mut(
                surface_pixels(surface),
                surface.width as usize * surface.height as usize * 4,
            )
        };

        // Thumb needs a duration (`duration == None` means no known length). Drawn after
        // `paint_frame_count` so the thumb paints over it at file start.
        if state.duration.is_some() {
            let radius = text_paint::scaled(5, scale).clamp(3, 12);
            let center_y = (layout.bar.top + layout.bar.bottom) / 2;
            for y in -radius..=radius {
                for x in -radius..=radius {
                    let distance = ((x * x + y * y) as f32).sqrt();
                    let coverage = (radius as f32 - distance + 0.5).clamp(0.0, 1.0);
                    put(
                        buffer,
                        width,
                        thumb + x,
                        center_y + y,
                        palette.foreground,
                        coverage,
                    );
                }
            }
        }
    }

    // Clocks right-aligned in boxes sized by `clock_width` (+1 px spare).
    paint_time(
        surface,
        palette,
        state.position,
        layout.elapsed,
        scale,
        true,
    );
    paint_time(surface, palette, state.duration, layout.total, scale, true);

    // GDI leaves alpha at 0; seal every pixel opaque (see `src/text/pin_chrome.rs` module docs).
    let buffer = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };
    for pixel in buffer.as_chunks_mut::<4>().0 {
        pixel[3] = 255;
    }
}

/// Draws the pause mark (two uprights) centered at `(center_x, center_y)`; `size` is the nominal
/// mark height.
pub(super) fn draw_pause_glyph(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    size: i32,
    ink: [u8; 3],
) {
    let bar = (size / 3).max(2);
    let gap = (size / 5).max(1);
    for left in [center_x - gap - bar, center_x + gap] {
        fill_box(
            buffer,
            width,
            RECT {
                left,
                top: center_y - size / 2,
                right: left + bar,
                bottom: center_y + size / 2,
            },
            ink,
            1.0,
        );
    }
}

/// Draws the stopped mark (right-pointing triangle) centered at `(center_x, center_y)`.
pub(super) fn draw_play_glyph(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    size: i32,
    ink: [u8; 3],
) {
    // Base at the left edge spanning the mark height; apex one column past base + size, drawn
    // through `fill_triangle` so the slanted edge gets sub-pixel coverage.
    let base = (center_x - size / 3) as f32;
    let half = (size / 2) as f32;
    fill_triangle(
        buffer,
        width,
        [
            (base, center_y as f32 - half),
            (base, center_y as f32 + half + 1.0),
            (base + size as f32 + 1.0, center_y as f32 + 0.5),
        ],
        ink,
        1.0,
    );
}

/// Draws a prev/next mark (bar + triangle) centered at `(center_x, center_y)` within `span` px.
///
/// Deliberately the bar+triangle mark, not the caption's `draw_chevron`: caption rows are dense so
/// uprights there would read as a resize grip, whereas the transport button has room for the
/// conventional track-step mark beside play/pause.
pub(super) fn draw_track_step(
    buffer: &mut [u8],
    width: i32,
    center_x: i32,
    center_y: i32,
    span: i32,
    color: [u8; 3],
    forward: bool,
) {
    let bar_width = (span / 4).max(1);
    let gap = (span / 6).max(1);
    let head = (span - bar_width - gap).max(1);
    let half = span / 2;

    // Bar sits on the leading edge for forward, trailing edge for back (the wall the triangle
    // pushes off).
    let bar_left = if forward {
        center_x + half - bar_width
    } else {
        center_x - half
    };
    fill_box(
        buffer,
        width,
        RECT {
            left: bar_left,
            top: center_y - half,
            right: bar_left + bar_width,
            bottom: center_y + half,
        },
        color,
        1.0,
    );

    // Triangle drawn via `fill_triangle` (scanlines cannot make the slanted edge); `far` is the
    // column at the bar side. Forward: base = far, apex = far + head + 1; back: base = far + 1,
    // apex = far - head.
    let far = if forward {
        center_x - half
    } else {
        center_x + half - 1
    };
    let (base, point) = if forward {
        (far as f32, (far + head + 1) as f32)
    } else {
        ((far + 1) as f32, (far - head) as f32)
    };
    fill_triangle(
        buffer,
        width,
        [
            (base, center_y as f32 - half as f32),
            (base, center_y as f32 + half as f32 + 1.0),
            (point, center_y as f32 + 0.5),
        ],
        color,
        1.0,
    );
}

/// Draws `[frame/total]` in `palette.number` at the start of the track rect while dragging; no-op
/// when the text (plus `scaled(6)` margin) does not fit in `rect`, or when `thumb` is within
/// `scaled(6)` px of the text box.
///
/// Drawn via GDI over the track; `paint_transport` paints the thumb after it and the next paint's
/// track fill restores the covered columns (see `paint_transport`).
fn paint_frame_count(
    surface: &DibSurface,
    palette: &ChromePalette,
    (frame, total): (usize, usize),
    rect: RECT,
    thumb: i32,
    scale: f32,
) {
    if rect.right <= rect.left {
        return;
    }

    let text = format!("[{frame}/{total}]");
    let style = caption_style(palette.number);
    let measured = measure_text(surface, &style, &text, scale);
    let room = text_paint::scaled(6, scale);
    if measured <= 0 || measured + room >= rect.right - rect.left {
        return;
    }

    let left = rect.left + room;
    if thumb >= left - text_paint::scaled(6, scale)
        && thumb <= left + measured + text_paint::scaled(6, scale)
    {
        return;
    }

    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    );
    let top = ((surface.height as i32 - cell) / 2).max(0);
    let box_ = RECT {
        left,
        top,
        right: left + measured,
        bottom: (top + cell).min(surface.height as i32),
    };
    let mut painter = text_paint::RunPainter::new(surface, scale);
    painter.draw(
        &text,
        box_.left,
        box_,
        &style,
        palette.number,
        palette.background,
    );
}

/// Paints the start button: hover/pressed wash and play/pause glyph (`draw_pause_glyph` when
/// `state.playing`, else `draw_play_glyph`).
fn paint_play_button(
    surface: &DibSurface,
    palette: &ChromePalette,
    state: &TransportState,
    rect: RECT,
    scale: f32,
) {
    if state.hovered == Some(TransportPart::Play) || state.pressed == Some(TransportPart::Play) {
        let wash = if state.pressed == Some(TransportPart::Play) {
            palette.hover(0.18)
        } else {
            palette.hover(0.10)
        };
        text_paint::fill_rect(surface, rect, wash);
    }

    let ink = palette.foreground;
    let width = surface.width as i32;
    let center_x = (rect.left + rect.right) / 2;
    let center_y = (rect.top + rect.bottom) / 2;
    let size = text_paint::scaled(9, scale).clamp(6, rect.bottom - rect.top);

    let buffer = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };

    // Pause glyph while playing, play glyph while stopped; shared with the card row via
    // `ControlGlyph`.
    if state.playing {
        draw_pause_glyph(buffer, width, center_x, center_y, size, ink);
    } else {
        draw_play_glyph(buffer, width, center_x, center_y, size, ink);
    }
}

/// Paints the FPS button: "FPS" text centered in the button box over the same chip wash as the
/// volume button. A picture that plays has no player pace and no speaker; the button names the
/// setting its slider changes.
fn paint_fps_button(
    surface: &DibSurface,
    palette: &ChromePalette,
    state: &TransportState,
    rect: RECT,
    scale: f32,
) {
    let pressed = state.pressed == Some(TransportPart::Fps);
    let buffer = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };
    let width = surface.width as i32;

    // Same chip radius and wash levels as the volume button.
    if state.hovered == Some(TransportPart::Fps) || pressed || state.fps_open {
        let radius = text_paint::scaled(VOLUME_BUTTON_RADIUS, scale) as f32;
        let wash = if pressed || state.fps_open {
            palette.hover(0.18)
        } else {
            palette.hover(0.10)
        };
        fill_round_rect(buffer, width, rect, radius, wash, wash, 1.0);
    }

    // Text centered in `rect` and clipped to it; cell height capped to button height.
    let style = caption_style(palette.foreground);
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    )
    .min((rect.bottom - rect.top).max(1));
    let measured = measure_text(surface, &style, "FPS", scale);
    let left = (rect.left + ((rect.right - rect.left - measured) / 2)).max(rect.left);
    let top = (rect.top + ((rect.bottom - rect.top - cell) / 2)).max(rect.top);
    let mut painter = text_paint::RunPainter::new(surface, scale);
    painter.draw(
        "FPS",
        left,
        RECT {
            left: rect.left,
            top,
            right: rect.right,
            bottom: (top + cell).min(rect.bottom),
        },
        &style,
        palette.foreground,
        palette.background,
    );
}

/// Paints the volume button: speaker glyph reflecting this pin's own level (not the tray setting),
/// drawn here because `PinnedPreview::volume` (`src/ui/preview_window/pin_model.rs`) is per-window.
fn paint_volume_button(
    surface: &DibSurface,
    palette: &ChromePalette,
    state: &TransportState,
    rect: RECT,
    scale: f32,
) {
    let pressed = state.pressed == Some(TransportPart::Volume);
    let buffer = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };
    let width = surface.width as i32;

    // Hover wash, or pressed/open wash while the popup is up: chip shape (`VOLUME_BUTTON_RADIUS`)
    // marks the control; the open popup keeps its source button lit.
    if state.hovered == Some(TransportPart::Volume) || pressed || state.volume_open {
        let radius = text_paint::scaled(VOLUME_BUTTON_RADIUS, scale) as f32;
        let wash = if pressed || state.volume_open {
            palette.hover(0.18)
        } else {
            palette.hover(0.10)
        };
        fill_round_rect(buffer, width, rect, radius, wash, wash, 1.0);
    }

    let center_x = (rect.left + rect.right) as f32 / 2.0;
    let center_y = (rect.top + rect.bottom) as f32 / 2.0;
    let side = (rect.bottom - rect.top).max(8);
    let size = (text_paint::scaled(17, scale) as f32).clamp(9.0, side as f32);
    let stroke = (GLYPH_STROKE_PIXELS * scale * 1.1).max(1.0);

    paint_speaker(
        buffer,
        width,
        (center_x, center_y),
        size,
        palette.foreground,
        stroke,
        state.volume,
    );
}

/// Draws the speaker glyph: body + cone, then a cross (`volume == 0`), one sound arc (`1..=33`),
/// or two arcs (`>= 34`). Arc count is only a loudness hint; what matters is whether any sound is
/// shown.
fn paint_speaker(
    buffer: &mut [u8],
    width: i32,
    center: (f32, f32),
    size: f32,
    ink: [u8; 3],
    stroke: f32,
    volume: u32,
) {
    let (center_x, center_y) = center;
    let half = size / 2.0;
    let point = |x: f32, y: f32| (center_x + x * half, center_y + y * half);

    // Body: speaker back and cone as one polygon.
    fill_polygon(
        buffer,
        width,
        &[
            point(-0.78, -0.26),
            point(-0.30, -0.26),
            point(0.10, -0.62),
            point(0.10, 0.62),
            point(-0.30, 0.26),
            point(-0.78, 0.26),
        ],
        ink,
        1.0,
    );

    if volume == 0 {
        // Cross over the sound arcs' area so the muted speaker does not read as a small icon.
        stroke_segment(
            buffer,
            width,
            point(0.30, -0.34),
            point(0.80, 0.34),
            stroke,
            ink,
            1.0,
        );
        stroke_segment(
            buffer,
            width,
            point(0.30, 0.34),
            point(0.80, -0.34),
            stroke,
            ink,
            1.0,
        );
        return;
    }

    let center = point(0.14, 0.0);
    stroke_arc(buffer, width, center, half * 0.44, stroke, ink, 1.0);
    if volume >= 34 {
        stroke_arc(buffer, width, center, half * 0.86, stroke, ink, 1.0);
    }
}

/// Named marks of this app's transport so callers (e.g. a sound card's buttons) can ask for a glyph
/// without duplicating geometry.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum ControlGlyph {
    /// Play triangle (stopped).
    Play,
    /// Pause uprights (playing).
    Pause,
    /// Track step back (bar + left-pointing triangle).
    Previous,
    /// Track step forward (bar + right-pointing triangle).
    Next,
    /// Speaker at `volume` (`0..=100`, 0 = crossed out).
    Volume(u32),
}

/// Paints one card-row control glyph into a card page surface; draws the mark only (the pointer
/// wash is the card's own paint from its theme, not this module's caption palette).
///
/// UNIT: premultiplied BGRA against a page already filled with the card colour; `DibSurface::pixels`
/// (`src/text/text_paint.rs`) ORs alpha to 255 on copy-out, so antialiased edges carry partial
/// coverage as in `src/text/audio_preview/page.rs::paint_window_button`.
pub(crate) fn paint_card_control(
    surface: &DibSurface,
    rect: RECT,
    glyph: ControlGlyph,
    ink: [u8; 3],
    scale: f32,
) {
    let width = surface.width as i32;
    let center_x = (rect.left + rect.right) / 2;
    let center_y = (rect.top + rect.bottom) / 2;
    let side = (rect.bottom - rect.top).max(8);

    let buffer = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            surface.width as usize * surface.height as usize * 4,
        )
    };

    match glyph {
        ControlGlyph::Play => draw_play_glyph(
            buffer,
            width,
            center_x,
            center_y,
            size_in(scale, side, 9),
            ink,
        ),
        ControlGlyph::Pause => draw_pause_glyph(
            buffer,
            width,
            center_x,
            center_y,
            size_in(scale, side, 9),
            ink,
        ),
        ControlGlyph::Previous => draw_track_step(
            buffer,
            width,
            center_x,
            center_y,
            size_in(scale, side, 12),
            ink,
            false,
        ),
        ControlGlyph::Next => draw_track_step(
            buffer,
            width,
            center_x,
            center_y,
            size_in(scale, side, 12),
            ink,
            true,
        ),
        // Speaker uses the transport's nominal size (17), not play's (9): it is the widest mark and
        // loses its cone at the smaller size.
        ControlGlyph::Volume(volume) => paint_speaker(
            buffer,
            width,
            (center_x as f32, center_y as f32),
            size_in(scale, side, 17) as f32,
            ink,
            (GLYPH_STROKE_PIXELS * scale * 1.1).max(1.0),
            volume,
        ),
    }
}

/// Scales `nominal` logical px by `scale` and clamps to `6..=side`; prevents a speck or an
/// oversized mark. Caller guarantees `side >= 8`.
pub(super) fn size_in(scale: f32, side: i32, nominal: i32) -> i32 {
    text_paint::scaled(nominal, scale).clamp(6, side)
}

/// Paints the volume popup into a raw BGRA buffer (window surface or its own overlay strip):
/// shadow, panel, groove, fill, collar + knob.
///
/// Over a hosted film only the popup's own strip is visible above the child host window (see
/// `src/ui/preview_window/pin_chrome_strips.rs` and `volume_popup_bounds`).
pub(crate) fn paint_volume_popup(
    buffer: &mut [u8],
    width: i32,
    palette: &ChromePalette,
    popup: &VolumePopup,
    volume: u32,
    held: bool,
) {
    let panel_height = (popup.panel.bottom - popup.panel.top).max(1) as f32;
    let scale = panel_height / VOLUME_PANEL_HEIGHT as f32;
    let radius = (VOLUME_PANEL_RADIUS * scale).max(1.0);
    let thumb = (VOLUME_THUMB_RADIUS * scale).max(2.0);

    // Shadow: panel silhouette offset down `round(2 * scale)` px, black at alpha 0.32.
    let shadow = (2.0 * scale).round().max(1.0) as i32;
    fill_round_rect(
        buffer,
        width,
        RECT {
            left: popup.panel.left,
            top: popup.panel.top + shadow,
            right: popup.panel.right,
            bottom: popup.panel.bottom + shadow,
        },
        radius,
        [0, 0, 0],
        [0, 0, 0],
        0.32,
    );

    // Panel: top `hover(0.08)` to bottom `hover(0.0)` at alpha 0.97, plus `hover(0.32)` hairline to
    // separate it from similar-coloured video.
    fill_round_rect(
        buffer,
        width,
        popup.panel,
        radius,
        palette.hover(0.08),
        palette.hover(0.0),
        0.97,
    );
    stroke_round_rect(
        buffer,
        width,
        popup.panel,
        radius,
        (1.0 * scale).round().max(1.0),
        palette.hover(0.32),
        1.0,
    );

    // Groove, filled with accent from the knob row down (only when `volume > 0`).
    let track_radius = (popup.track.right - popup.track.left) as f32 / 2.0;
    let groove = palette.hover(0.22);
    fill_round_rect(
        buffer,
        width,
        popup.track,
        track_radius,
        groove,
        groove,
        0.9,
    );

    let row = volume_thumb_row(popup.track, volume);
    if volume > 0 {
        fill_round_rect(
            buffer,
            width,
            RECT {
                left: popup.track.left,
                top: row,
                right: popup.track.right,
                bottom: popup.track.bottom,
            },
            track_radius,
            palette.accent,
            palette.accent,
            1.0,
        );
    }

    // Collar disc (`hover(0.0)`) under the knob keeps it legible over the filled or empty groove;
    // knob is accent while held, foreground otherwise.
    let center_x = (popup.track.left + popup.track.right) as f32 / 2.0;
    let center_y = row as f32;
    fill_disc(
        buffer,
        width,
        center_x,
        center_y,
        thumb + (VOLUME_COLLAR_PIXELS * scale).max(1.0),
        palette.hover(0.0),
        1.0,
    );
    let ink = if held {
        palette.accent
    } else {
        palette.foreground
    };
    fill_disc(buffer, width, center_x, center_y, thumb, ink, 1.0);
}

/// Paints the FPS popup into a raw BGRA buffer: same structure as `paint_volume_popup` but flat
/// `fps_panel_colour`, knob at `fps_thumb_row`, accent fill when `fps > 1`.
///
/// The pace figure is not drawn here: GDI needs a device context, so `paint_fps_popup_text` draws
/// it onto the surface afterwards.
pub(crate) fn paint_fps_popup(
    buffer: &mut [u8],
    width: i32,
    palette: &ChromePalette,
    popup: &VolumePopup,
    fps: u32,
    max: u32,
    held: bool,
) {
    let panel_height = (popup.panel.bottom - popup.panel.top).max(1) as f32;
    let scale = panel_height / VOLUME_PANEL_HEIGHT as f32;
    let radius = (VOLUME_PANEL_RADIUS * scale).max(1.0);
    let thumb = (VOLUME_THUMB_RADIUS * scale).max(2.0);

    // Same shadow/panel geometry as the volume popup, but flat `fps_panel_colour` (no top-to-bottom
    // gradient) because the figure is drawn directly on the panel colour (see `paint_fps_popup_text`).
    let shadow = (2.0 * scale).round().max(1.0) as i32;
    fill_round_rect(
        buffer,
        width,
        RECT {
            left: popup.panel.left,
            top: popup.panel.top + shadow,
            right: popup.panel.right,
            bottom: popup.panel.bottom + shadow,
        },
        radius,
        [0, 0, 0],
        [0, 0, 0],
        0.32,
    );
    let face = fps_panel_colour(palette);
    fill_round_rect(buffer, width, popup.panel, radius, face, face, 0.97);
    stroke_round_rect(
        buffer,
        width,
        popup.panel,
        radius,
        (1.0 * scale).round().max(1.0),
        palette.hover(0.32),
        1.0,
    );

    // Groove fill: accent from knob row down while `fps > 1`.
    let track_radius = (popup.track.right - popup.track.left) as f32 / 2.0;
    let groove = palette.hover(0.22);
    fill_round_rect(
        buffer,
        width,
        popup.track,
        track_radius,
        groove,
        groove,
        0.9,
    );

    let row = fps_thumb_row(popup.track, fps, max);
    if fps > 1 {
        fill_round_rect(
            buffer,
            width,
            RECT {
                left: popup.track.left,
                top: row,
                right: popup.track.right,
                bottom: popup.track.bottom,
            },
            track_radius,
            palette.accent,
            palette.accent,
            1.0,
        );
    }

    let center_x = (popup.track.left + popup.track.right) as f32 / 2.0;
    let center_y = row as f32;
    fill_disc(
        buffer,
        width,
        center_x,
        center_y,
        thumb + (VOLUME_COLLAR_PIXELS * scale).max(1.0),
        palette.hover(0.0),
        1.0,
    );
    let ink = if held {
        palette.accent
    } else {
        palette.foreground
    };
    fill_disc(buffer, width, center_x, center_y, thumb, ink, 1.0);
}

/// Flat panel colour for the FPS popup: `palette.hover(0.06)`. One colour rather than a gradient
/// because the GDI-drawn figure blends against this exact background (see `paint_fps_popup_text`).
fn fps_panel_colour(palette: &ChromePalette) -> [u8; 3] {
    palette.hover(0.06)
}

/// Draws the held pace number in `palette.blue` (`ChromePalette::blue`, theme
/// `entity.name.function` scope) inside `fps_popup_text_rect`, at the panel's top above the groove.
///
/// GOTCHA: GDI writes alpha 0 inside ClearType glyphs; the panel is painted at alpha 0.97, so
/// per-pixel alpha under the text box is saved before `RunPainter::draw` and restored afterwards.
/// Background colour is `fps_panel_colour` so the text box matches the flat panel.
pub(crate) fn paint_fps_popup_text(
    surface: &DibSurface,
    palette: &ChromePalette,
    popup: &VolumePopup,
    fps: u32,
    dpi: u32,
) {
    let rect = fps_popup_text_rect(popup, dpi);
    if rect.right <= rect.left || rect.bottom <= rect.top {
        return;
    }

    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let style = caption_style(palette.blue);
    let text = fps.to_string();
    let measured = measure_text(surface, &style, &text, scale);
    let left = (rect.left + ((rect.right - rect.left - measured) / 2)).max(rect.left);
    let box_ = RECT {
        right: (left + measured).min(rect.right),
        ..rect
    };

    // Save panel alpha under the text box; GDI writes 0 alpha inside ClearType glyphs.
    let stride = surface.width as usize;
    let alpha_under: Vec<u8> = {
        let pixels = unsafe {
            std::slice::from_raw_parts(
                surface_pixels(surface),
                stride * surface.height as usize * 4,
            )
        };
        let mut alphas = Vec::with_capacity(
            ((box_.right - box_.left).max(0) * (box_.bottom - box_.top).max(0)) as usize,
        );
        for y in box_.top.max(0)..box_.bottom.min(surface.height as i32) {
            for x in box_.left.max(0)..box_.right.min(surface.width as i32) {
                alphas.push(pixels[(y as usize * stride + x as usize) * 4 + 3]);
            }
        }
        alphas
    };

    let mut painter = text_paint::RunPainter::new(surface, scale);
    painter.draw(
        &text,
        left,
        box_,
        &style,
        palette.blue,
        fps_panel_colour(palette),
    );
    drop(painter);

    let pixels = unsafe {
        std::slice::from_raw_parts_mut(
            surface_pixels(surface),
            stride * surface.height as usize * 4,
        )
    };
    let mut at = 0;
    for y in box_.top.max(0)..box_.bottom.min(surface.height as i32) {
        for x in box_.left.max(0)..box_.right.min(surface.width as i32) {
            if let Some(alpha) = alpha_under.get(at) {
                pixels[(y as usize * stride + x as usize) * 4 + 3] = *alpha;
            }
            at += 1;
        }
    }
}

/// Text box for the FPS figure: `FPS_PANEL_TEXT_GAP` below the panel top, 1 px inset left/right,
/// height capped to the gap above `popup.track.top`, floor `top + 1` so the number is still drawn
/// on a squeezed panel.
pub(crate) fn fps_popup_text_rect(popup: &VolumePopup, dpi: u32) -> RECT {
    let scale = super::primitives::DpiScale::from_dpi(dpi).factor();
    let cell = text_paint::scaled(
        text_paint::LEVEL_FONT_PIXELS[text_paint::BODY_LEVEL as usize],
        scale,
    )
    .max(1);
    let gap = text_paint::scaled(FPS_PANEL_TEXT_GAP, scale).max(1);
    let top = (popup.panel.top + gap).max(0);

    RECT {
        left: popup.panel.left + 1,
        top,
        right: popup.panel.right - 1,
        // Floor of 1 px keeps the figure drawable even when the panel is squeezed below its gaps.
        bottom: (top + cell).min(popup.track.top - gap).max(top + 1),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn clearing_the_clock_widths_gives_the_measured_clocks_back() {
        CLOCK_WIDTHS.with(|widths| {
            widths.borrow_mut().insert(("0:00".to_string(), 96), 24);
        });
        assert!(!CLOCK_WIDTHS.with(|widths| widths.borrow().is_empty()));

        clear_clock_widths();

        assert!(
            CLOCK_WIDTHS.with(|widths| widths.borrow().is_empty()),
            "the thread's grown clock widths are given back"
        );
    }
}
