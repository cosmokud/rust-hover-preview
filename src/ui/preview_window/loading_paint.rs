//! Loading and transient spinners: the straight-alpha BGRA hover loading frame, the pinned
//! band arc and its caption twin, and the corner overlay for a streaming still.

use super::*;

/// Paint cadence (ms) for a pinned spinner arc: one turn per frame, ~30 Hz.
/// Used by `PinArc::due` (`src/ui/preview_window/pin_install.rs`) for `PinLoad.arc` and the
/// `PinWait` alias (`src/ui/preview_window/pin_walk.rs`).
pub(super) const SPINNER_TURN_MS: u32 = 33;
/// Render one straight-alpha BGRA loading-spinner frame (`width * height * 4` bytes): 270-degree
/// white arc with quadratic ease-in from tail to head over a dark halo (shade 12) on a
/// transparent box.
/// UNIT: B,G,R,A per pixel; RGB is the straight grey shade, A the computed coverage (not
/// premultiplied; `compose_preview_row` premultiplies on composition). No backdrop outside the
/// ring+halo, so a waiting hover shows a spinner, not a square.
/// Radius = `min(width, height) * 0.08` clamped `10..=32` px; thickness = `radius * 0.32`
/// clamped `2.5..=7.0` px; halo width = thickness, halo opacity 0.85.
pub(super) fn render_loading_frame(width: u32, height: u32, angle: f32) -> Vec<u8> {
    let total_pixels = (width as usize) * (height as usize);
    let mut pixels = vec![0u8; total_pixels * 4];

    let cx = width as f32 / 2.0;
    let cy = height as f32 / 2.0;

    // UNIT: px; radius and thickness scale with the box, clamped.
    let radius = (width.min(height) as f32 * 0.08).clamp(10.0, 32.0);
    let thickness = (radius * 0.32).clamp(2.5, 7.0);
    // Halo width scales with the arc (`halo_width = thickness`); opacity is fixed. Shade is dark
    // enough to read over a light file list and still a shadow rather than a second arc.
    let halo_width = thickness;
    let halo_opacity = 0.85;
    let halo_shade = 12.0;

    let two_pi = std::f32::consts::PI * 2.0;
    let arc_length = std::f32::consts::PI * 1.5; // 270-degree arc

    // Walk only the ring + halo bounding box: reach = radius + thickness + halo_width + 1 px
    // for the anti-aliased edge.
    let reach = radius + thickness + halo_width + 1.0;
    let min_x = ((cx - reach).max(0.0)) as u32;
    let max_x = ((cx + reach).min(width as f32 - 1.0)) as u32;
    let min_y = ((cy - reach).max(0.0)) as u32;
    let max_y = ((cy + reach).min(height as f32 - 1.0)) as u32;

    for y in min_y..=max_y {
        for x in min_x..=max_x {
            let dx = x as f32 + 0.5 - cx;
            let dy = y as f32 + 0.5 - cy;
            let dist = (dx * dx + dy * dy).sqrt();

            let ring_dist = (dist - radius).abs();
            if ring_dist > thickness + halo_width {
                continue;
            }

            let pixel_angle = dy.atan2(dx);
            let relative = (pixel_angle - angle).rem_euclid(two_pi);
            if relative > arc_length {
                continue;
            }

            // Ease-in from tail (`relative == 0`) to head (`relative == arc_length`).
            let t = relative / arc_length;
            let t_smooth = t * t; // quadratic ease-in

            // Arc coverage: full inside `ring_dist <= thickness - 1`, 1 px anti-aliased
            // falloff to `thickness`. Halo: full under the arc, fades to 0 at
            // `thickness + halo_width`.
            let arc = (1.0 - (ring_dist - thickness + 1.0).max(0.0)).clamp(0.0, 1.0) * t_smooth;
            let halo = (1.0 - (ring_dist - thickness).max(0.0) / halo_width).clamp(0.0, 1.0)
                * halo_opacity
                * t_smooth;

            // Straight-alpha arc over halo: alpha = combined coverage; shade = coverage-
            // weighted mean (255 where the arc covers, halo_shade where only halo does).
            let alpha = arc + halo * (1.0 - arc);
            if alpha <= 0.0 {
                continue;
            }
            let shade = ((255.0 * arc + halo_shade * halo * (1.0 - arc)) / alpha).clamp(0.0, 255.0);

            let idx = ((y * width + x) * 4) as usize;
            let shade = shade as u8;
            pixels[idx] = shade; // B
            pixels[idx + 1] = shade; // G
            pixels[idx + 2] = shade; // R
            pixels[idx + 3] = (alpha.clamp(0.0, 1.0) * 255.0) as u8;
        }
    }

    pixels
}

/// Loading `MediaData` (`MediaType::Loading`, one frame from `render_loading_frame` at angle
/// 0, 33 ms frame delay, `loading_start` set).
/// GOTCHA: the 33 ms delay is duplicated in `ImageFrame::new`, `SPINNER_TURN_MS`, and
/// `MediaData::update_loading_frame` (`src/ui/preview_window/media_data.rs`); keep in step.
pub(super) fn create_loading_media(width: u32, height: u32) -> MediaData {
    let pixels = render_loading_frame(width, height, 0.0);
    let frame = ImageFrame::new(pixels, width, height, 33);
    MediaData {
        frames: vec![Arc::new(frame)],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::Loading,
        stream_cancel: None,
        video_process: None,
        loading_start: Some(Instant::now()),
        text_state: None,
        audio_scale: None,
        animation: AnimationPlayback::default(),
        paused: false,
        shown_for_the_hand: None,
    }
}

/// Loading `MediaData` carrying `kind`, so a cold pin's chrome (caption, bar, band) is laid out
/// for the file's kind instead of a spinner (`src/ui/preview_window/pin_install.rs::take_up_a_cold_pin`).
///
/// CONTRACT: `Some(kind)` composites the transparent arc frame over an opaque BGRA fill
/// `[36, 36, 40]` and sets alpha 255: the pin window comes up on this stand-in at the press, so
/// a transparent band would show the backdrop (e.g. checkerboard) for the whole load. `None`
/// returns the plain transparent frame (`create_loading_media`). Hover loading keeps its
/// transparency: its box is sized to the arc and has no backdrop behind it. The install that
/// follows replaces this with the loader's real media (a wrong anticipated kind lasts one frame).
pub(super) fn create_loading_media_of_kind(
    width: u32,
    height: u32,
    kind: Option<MediaType>,
) -> MediaData {
    match kind {
        Some(kind) => {
            let mut media = create_loading_media(width, height);
            media.media_type = kind;
            // Opaque fill in BGRA order: neutral dark between halo shade and white arc, so
            // neither edge of the ring is lost against it.
            const FILL: [u32; 3] = [36, 36, 40];
            if let Some(frame) = media.frames.first_mut().and_then(Arc::get_mut) {
                for pixel in frame.pixels.as_chunks_mut::<4>().0 {
                    let alpha = pixel[3] as u32;
                    if alpha < 255 {
                        let behind = 255 - alpha;
                        for channel in 0..3 {
                            pixel[channel] = (pixel[channel] as u32 * alpha / 255
                                + FILL[channel] * behind / 255)
                                as u8;
                        }
                        pixel[3] = 255;
                    }
                }
            }
            media
        }
        None => create_loading_media(width, height),
    }
}

/// Pinned-window spinner arc geometry, px (`UNIT: window pixels`): same 270-degree white arc
/// over dark halo and ease as `render_loading_frame`, sized for the middle of a band. Drawn
/// straight onto the band (`paint_pin_spinner`), not into an allocated frame.
pub(super) const PIN_ARC_RADIUS: f32 = 20.0;
pub(super) const PIN_ARC_THICKNESS: f32 = 5.0;
/// Halo: extends `PIN_ARC_HALO` px past the arc (same value as thickness); opacity and shade
/// match `render_loading_frame`'s halo (shade 12).
pub(super) const PIN_ARC_HALO: f32 = 5.0;
pub(super) const PIN_ARC_HALO_OPACITY: f32 = 0.85;
pub(super) const PIN_ARC_HALO_SHADE: f32 = 12.0;
/// Half-size (px) of the square walked around the arc centre: radius + thickness + halo + 1 px
/// fade edge, as `i32` (`paint_pin_spinner` walks this either side of centre).
pub(super) const PIN_ARC_REACH: i32 =
    (PIN_ARC_RADIUS + PIN_ARC_THICKNESS + PIN_ARC_HALO + 1.0) as i32;

/// Publish a pinned window's wait start as ms since `PIN_ARC_BASE` (min 1, `Release`) or clear
/// it (`None` -> 0); read by `pin_arc_angle`.
///
/// VALUE: `started.map_or(0, max(1, checked_duration_since(PIN_ARC_BASE).as_millis()))`; a start
/// in the base's first millisecond still stores 1, so `0` uniquely means "no wait". A start
/// before the lazy base clamps to 1 (turns from the base moment).
/// WHY moment, not age: `pin_arc_angle` computes elapsed - since, so publishing a growing age
/// each turn would cancel the clock and freeze the arc at one angle.
/// NOTE: callers publish only after the `spinner_delay_ms` delay has elapsed
/// (`src/ui/preview_window/pin_install.rs::PinArc::due`); this function does not delay.
pub(super) fn pin_arc_set(started: Option<Instant>) {
    // 0 means no arc; a published start always stores >= 1 ms since the base. A start before
    // the lazy base clamps to 1 (starts from the base).
    PIN_ARC.store(
        started.map_or(0, |started| {
            started
                .checked_duration_since(*PIN_ARC_BASE)
                .map_or(1, |offset| (offset.as_millis() as u64).max(1))
        }),
        Ordering::Release,
    );
}

/// Angle (radians) of the published pinned-wait arc, or `None` when `PIN_ARC` is 0.
/// `elapsed = PIN_ARC_BASE.elapsed().saturating_sub(since_ms)`; angle = `elapsed_secs * 2.4 * PI`
/// (1.2 rev/s). Drawn from by `paint_pin_spinner` and the caption arc
/// (`src/text/pin_chrome/caption.rs::paint_caption` via `Caption::loading` set in
/// `src/ui/preview_window/paint.rs`), so both turn together.
pub(super) fn pin_arc_angle() -> Option<f32> {
    let since = PIN_ARC.load(Ordering::Acquire);
    if since == 0 {
        return None;
    }

    let elapsed = PIN_ARC_BASE
        .elapsed()
        .saturating_sub(Duration::from_millis(since));
    Some(elapsed.as_secs_f32() * std::f32::consts::PI * 2.4)
}

/// Whether the pin's media band currently shows a film: `current_media_type()` is `Video`
/// (external player window) or `NativeVideo` (media-engine frames composed into this app's
/// surface). Caller `src/ui/preview_window/paint.rs` skips `paint_pin_spinner` over a film: an
/// arc over a moving picture reads as a stuck spinner, and the film's next frame already says
/// the window answers; the hold's box changes hands with the picture regardless.
pub(super) fn the_band_shows_a_film() -> bool {
    matches!(
        current_media_type(),
        Some(MediaType::Video | MediaType::NativeVideo)
    )
}

/// Draw the pinned-wait arc over a composed BGRA media band in place (`out_width` px wide;
/// band rows `band_top..band_top + band_height`).
///
/// ORDER: no-op unless `pin_arc_angle()` is `Some`; skips when `band_height` or `out_width` is
/// `<= 2 * PIN_ARC_REACH` (no room for a whole ring). Centre = band centre: full window for
/// overlay chrome (`band_top` 0, whole height), else between caption, transport and playlist
/// rows (`src/ui/preview_window/pin_model.rs::pinned_band_rows`).
/// WHY over the band, not instead of it: the pin keeps showing the old file while the next
/// decodes; clearing the band would show a frozen/empty window for the decode duration. Halo
/// keeps the arc legible over light and dark pictures.
pub(super) fn paint_pin_spinner(out: &mut [u8], out_width: u32, band_top: i32, band_height: i32) {
    let Some(angle) = pin_arc_angle() else {
        return;
    };

    let band_top = band_top.max(0) as u32;
    let band_height = band_height.max(1) as u32;
    if band_height <= PIN_ARC_REACH as u32 * 2 || out_width <= PIN_ARC_REACH as u32 * 2 {
        return;
    }

    // Band centre; see `pinned_band_rows`.
    let centre_x = out_width as f32 / 2.0;
    let centre_y = band_top as f32 + band_height as f32 / 2.0;

    let left = (centre_x as i32 - PIN_ARC_REACH).max(0) as u32;
    let right = ((centre_x as i32 + PIN_ARC_REACH) as u32).min(out_width - 1);
    let top = (centre_y as i32 - PIN_ARC_REACH).max(0) as u32;
    let bottom = ((centre_y as i32 + PIN_ARC_REACH) as u32).min(band_top + band_height - 1);

    let two_pi = std::f32::consts::PI * 2.0;
    let arc_length = std::f32::consts::PI * 1.5; // 270-degree arc
    let out_width = out_width as usize;

    for y in top..=bottom {
        for x in left..=right {
            let dx = x as f32 + 0.5 - centre_x;
            let dy = y as f32 + 0.5 - centre_y;
            let dist = (dx * dx + dy * dy).sqrt();

            // Ring + halo only: skip pixels farther than thickness + halo from the ring.
            let ring_dist = (dist - PIN_ARC_RADIUS).abs();
            if ring_dist > PIN_ARC_THICKNESS + PIN_ARC_HALO {
                continue;
            }

            let relative = (dy.atan2(dx) - angle).rem_euclid(two_pi);
            if relative > arc_length {
                continue;
            }

            // Ease-in `t^2` tail -> head; 1 px anti-aliased arc edge over halo edge.
            let t_smooth = (relative / arc_length).powi(2);
            let arc =
                (1.0 - (ring_dist - PIN_ARC_THICKNESS + 1.0).max(0.0)).clamp(0.0, 1.0) * t_smooth;
            let halo = (1.0 - (ring_dist - PIN_ARC_THICKNESS).max(0.0) / PIN_ARC_HALO)
                .clamp(0.0, 1.0)
                * PIN_ARC_HALO_OPACITY
                * t_smooth;

            let index = (y as usize * out_width + x as usize) * 4;
            let Some(pixel) = out.get_mut(index..index + 4) else {
                continue;
            };

            blend_pin_arc_pixel(arc, halo, pixel);
        }
    }
}

/// Composite one pinned-arc sample over one destination pixel in place.
///
/// CONTRACT: `arc`/`halo` are 0..=1 coverages (already ease-weighted); `destination` is
/// premultiplied BGRA as left by `compose_preview_row` (`src/ui/preview_window/pixels.rs`), so
/// RGB is scaled by `alpha` with the destination kept at `1 - alpha`, and alpha is coverage
/// `0..=255`. `alpha == 0` leaves the destination untouched. Shade = coverage-weighted mean
/// (255 where arc covers, `PIN_ARC_HALO_SHADE` where only halo does).
pub(super) fn blend_pin_arc_pixel(arc: f32, halo: f32, destination: &mut [u8]) {
    let alpha = (arc + halo * (1.0 - arc)).clamp(0.0, 1.0);
    if alpha <= 0.0 {
        return;
    }

    let shade = ((255.0 * arc + PIN_ARC_HALO_SHADE * halo * (1.0 - arc)) / alpha).clamp(0.0, 255.0);
    let keep = 1.0 - alpha;

    // RGB then coverage: arc colour over the band (not replacing it), so the halo reads as a
    // shadow.
    for channel in destination.iter_mut().take(3) {
        *channel = (shade * alpha + f32::from(*channel) * keep).clamp(0.0, 255.0) as u8;
    }
    destination[3] = (alpha * 255.0 + f32::from(destination[3]) * keep).clamp(0.0, 255.0) as u8;
}

/// Corner streaming-spinner geometry, px in frame coordinates: ring radius, ring thickness,
/// and distance from the frame's right/bottom edge to the ring's outer edge.
pub(super) const SPINNER_OVERLAY_RADIUS: f32 = 8.0;
pub(super) const SPINNER_OVERLAY_THICKNESS: f32 = 2.5;
pub(super) const SPINNER_OVERLAY_PADDING: f32 = 12.0;

/// Frame box (`FrameBox`, px) holding the bottom-right corner spinner whole: `reach = radius +
/// thickness + 4.0 px backdrop disc + 1.0 px fade edge` around the centre (centre = frame edge -
/// `SPINNER_OVERLAY_PADDING` - radius - thickness, so the ring's outer edge is padding from the
/// frame edge), clamped to the frame.
/// CONTRACT: `None` when `width < 24 || height < 24`. This exact box is both what
/// `copy_frame_box_into` copies and what `overlay_loading_spinner` draws into
/// (`src/ui/preview_window/paint.rs::render_layered_preview_at`); they must agree.
pub(super) fn spinner_overlay_box(width: u32, height: u32) -> Option<FrameBox> {
    if width < 24 || height < 24 {
        return None;
    }

    // Same reach `overlay_loading_spinner` walks: backdrop_r = radius + thickness + 4.0, plus 1
    // px fade edge; box is never smaller than what is drawn in it.
    let reach = SPINNER_OVERLAY_RADIUS + SPINNER_OVERLAY_THICKNESS + 4.0 + 1.0;
    let cx =
        width as f32 - SPINNER_OVERLAY_PADDING - SPINNER_OVERLAY_RADIUS - SPINNER_OVERLAY_THICKNESS;
    let cy = height as f32
        - SPINNER_OVERLAY_PADDING
        - SPINNER_OVERLAY_RADIUS
        - SPINNER_OVERLAY_THICKNESS;

    let left = ((cx - reach).max(0.0)) as u32;
    let top = ((cy - reach).max(0.0)) as u32;
    let right = ((cx + reach).min(width as f32 - 1.0)) as u32;
    let bottom = ((cy + reach).min(height as f32 - 1.0)) as u32;

    Some(FrameBox {
        left,
        top,
        width: right - left + 1,
        height: bottom - top + 1,
    })
}

/// Draw the corner streaming spinner in place on a box of BGRA pixels copied from a frame:
/// 45%-opacity multiplicative dark disc (RGB only) under a white 270-degree arc (RGB blend;
/// destination alpha channel untouched).
/// GOTCHA: geometry is in frame coordinates - the centre is `SPINNER_OVERLAY_PADDING` in from
/// the *frame's* bottom-right minus radius/thickness, not from the box's - clamped to both box
/// `area` and the frame. `area` must be `spinner_overlay_box(width, height)`. No-op when
/// `pixels.len() < area.bytes()`.
pub(super) fn overlay_loading_spinner(
    pixels: &mut [u8],
    area: FrameBox,
    frame_width: u32,
    frame_height: u32,
    angle: f32,
) {
    if pixels.len() < area.bytes() {
        return;
    }

    let (left, top) = (area.left, area.top);
    let (width, height) = (area.width, area.height);

    let radius = SPINNER_OVERLAY_RADIUS;
    let thickness = SPINNER_OVERLAY_THICKNESS;
    let backdrop_r = radius + thickness + 4.0;

    // Centre in the bottom-right corner, in frame coordinates (see `spinner_overlay_box`).
    let cx = frame_width as f32 - SPINNER_OVERLAY_PADDING - radius - thickness;
    let cy = frame_height as f32 - SPINNER_OVERLAY_PADDING - radius - thickness;

    let min_x = (((cx - backdrop_r - 1.0).max(0.0)) as u32).max(left);
    let max_x =
        (((cx + backdrop_r + 1.0).min(frame_width as f32 - 1.0)) as u32).min(left + width - 1);
    let min_y = (((cy - backdrop_r - 1.0).max(0.0)) as u32).max(top);
    let max_y =
        (((cy + backdrop_r + 1.0).min(frame_height as f32 - 1.0)) as u32).min(top + height - 1);

    let two_pi = std::f32::consts::PI * 2.0;
    let arc_length = std::f32::consts::PI * 1.5;

    for y in min_y..=max_y {
        for x in min_x..=max_x {
            let dx = x as f32 + 0.5 - cx;
            let dy = y as f32 + 0.5 - cy;
            let dist = (dx * dx + dy * dy).sqrt();
            let idx = (((y - top) * width + (x - left)) * 4) as usize;
            if idx + 3 >= pixels.len() {
                continue;
            }

            // Backdrop disc: multiply RGB by 1 - up to 0.45 at the centre; alpha unchanged.
            if dist <= backdrop_r {
                let edge = (1.0 - (dist - backdrop_r + 1.0).max(0.0)).clamp(0.0, 1.0);
                let bg_alpha = 0.45 * edge;
                if bg_alpha > 0.0 {
                    pixels[idx] = ((pixels[idx] as f32) * (1.0 - bg_alpha)) as u8;
                    pixels[idx + 1] = ((pixels[idx + 1] as f32) * (1.0 - bg_alpha)) as u8;
                    pixels[idx + 2] = ((pixels[idx + 2] as f32) * (1.0 - bg_alpha)) as u8;
                }
            }

            // White arc ring; 1 px anti-aliased edge.
            let ring_dist = (dist - radius).abs();
            if ring_dist > thickness + 1.0 {
                continue;
            }
            let edge_alpha = (1.0 - (ring_dist - thickness + 1.0).max(0.0)).clamp(0.0, 1.0);
            if edge_alpha <= 0.0 {
                continue;
            }
            let pixel_angle = dy.atan2(dx);
            let relative = (pixel_angle - angle).rem_euclid(two_pi);
            if relative <= arc_length {
                let t = relative / arc_length;
                let t_smooth = t * t;
                let alpha = edge_alpha * t_smooth;
                let blend = |bg_c: u8, fg: u8, a: f32| -> u8 {
                    ((bg_c as f32) * (1.0 - a) + (fg as f32) * a).clamp(0.0, 255.0) as u8
                };
                pixels[idx] = blend(pixels[idx], 255, alpha);
                pixels[idx + 1] = blend(pixels[idx + 1], 255, alpha);
                pixels[idx + 2] = blend(pixels[idx + 2], 255, alpha);
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Regression: two paints under one published wait, one cadence (60 ms) apart, differ.
    /// Publishing the wait's age instead of its start moment would freeze the angle
    /// (see `pin_arc_set`).
    #[test]
    fn a_published_wait_paints_a_turning_arc() {
        let (width, height) = (200u32, 200u32);
        let blank = || {
            let mut surface = vec![40u8; (width as usize) * (height as usize) * 4];
            for pixel in surface.as_chunks_mut::<4>().0 {
                pixel[3] = 255;
            }
            surface
        };

        let started = Instant::now() - Duration::from_millis(500);
        pin_arc_set(Some(started));

        let mut first = blank();
        paint_pin_spinner(&mut first, width, 0, height as i32);
        assert_ne!(first, blank(), "a wait up is an arc drawn");

        // Republish the same start (loop republishes every turn): angle is time since it.
        pin_arc_set(Some(started));
        std::thread::sleep(Duration::from_millis(60));
        let mut second = blank();
        paint_pin_spinner(&mut second, width, 0, height as i32);

        pin_arc_set(None);

        assert_ne!(
            first, second,
            "and the arc a cadence later is not the arc it was: it is turning"
        );
    }
}
