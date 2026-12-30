//! Pixel pipeline for previews and pins: header-sniffed image decode and dimensions, float/HDR
//! tone mapping, RGBA->BGRA conversion, backdrop compose/blend, preview scaling, and the shared
//! GIF canvas (compositing + disposal).

use super::*;

/// Decode `path` with the `image` crate, format guessed from magic bytes rather than from the
/// file extension, under the shared decode budget (`image_decode_limits`: `max_alloc =`
/// `decode_budget_bytes`).
///
/// Caller `load.rs::load_static_image` reaches this only for files routed as pictures, so content
/// (not name) decides the decoder. `None` on open, sniff, or decode failure.
pub(super) fn decode_image_with_header_check(path: &PathBuf) -> Option<image::DynamicImage> {
    let mut reader = image::ImageReader::open(path)
        .ok()?
        .with_guessed_format()
        .ok()?;
    reader.limits(image_decode_limits());

    reader.decode().ok()
}

/// Source size `(width, height)` from the file header, extension ignored except for camera raws.
///
/// ORDER: non-raw -> `image` header sniff (`with_guessed_format` -> `into_dimensions`), then
/// `codec_dimensions` (`wic_image`, `dds_image`, `webp_image`). Raw
/// (`src/formats/codecs.rs::is_raw_extension`) -> `codec_dimensions` first, then
/// `src/readers/raw_preview.rs::dimensions` (largest embedded preview), and the header only as a
/// last resort: a raw TIFF's first IFD is often a thumbnail strip before the full-size directory,
/// so header-first would lay out a thumbnail-shaped preview. What the Windows codec reports is
/// the size the raw is developed at.
pub(super) fn image_dimensions_with_header_check(path: &Path) -> Option<(u32, u32)> {
    let from_header = image::ImageReader::open(path)
        .ok()
        .and_then(|reader| reader.with_guessed_format().ok())
        .and_then(|reader| reader.into_dimensions().ok());

    if crate::formats::codecs::is_raw_extension(path) {
        if let Some(size) =
            codec_dimensions(path).or_else(|| crate::readers::raw_preview::dimensions(path))
        {
            return Some(size);
        }
    }

    from_header.or_else(|| codec_dimensions(path))
}

/// Size reported by the non-`image` decoders, tried in order:
/// `src/readers/wic_image.rs::dimensions` (Windows WIC codec: HEIF/AVIF/JXL/etc., still WebP when
/// the WebP extension is installed), `src/readers/dds_image.rs::dimensions` (app's DDS header
/// reader), `src/readers/webp_image.rs::dimensions` (bundled libwebp, the usual Windows 10 fallback
/// with no WebP codec). `None` when no reader answers.
pub(super) fn codec_dimensions(path: &Path) -> Option<(u32, u32)> {
    wic_image::dimensions(path)
        .or_else(|| dds_image::dimensions(path))
        .or_else(|| webp_image::dimensions(path))
}

/// 8-bit RGBA for a float/light-valued picture (`ImageRgb32F` or `ImageRgba32F` only); `None` for
/// every level-holding variant (PNG, JPEG, BMP, any 8/16-bit picture), so levels are never put
/// through a transfer twice.
///
/// `Some` input comes from Radiance `.hdr` (3 channels) or `.exr` (3 channels, or 4 with alpha).
/// RGB goes through `tone_map::ToneMap::current().encode` (exposure -> curve -> sRGB); alpha goes
/// through `tone_mapped_alpha` with no curve. Output is RGBA8, `width * height * 4` bytes.
pub(super) fn tone_mapped_image(img: &image::DynamicImage) -> Option<image::RgbaImage> {
    let (samples, channels, width, height) = match img {
        image::DynamicImage::ImageRgb32F(buffer) => (
            buffer.as_raw().as_slice(),
            3,
            buffer.width(),
            buffer.height(),
        ),
        image::DynamicImage::ImageRgba32F(buffer) => (
            buffer.as_raw().as_slice(),
            4,
            buffer.width(),
            buffer.height(),
        ),
        _ => return None,
    };

    let tone = tone_map::ToneMap::current();
    let count = width as usize * height as usize;
    let mut pixels = vec![0u8; count * 4];

    for index in 0..count {
        let texel = &samples[index * channels..][..channels];

        let alpha = if channels == 4 { texel[3] } else { 1.0 };

        let at = index * 4;
        pixels[at] = tone.encode(texel[0]);
        pixels[at + 1] = tone.encode(texel[1]);
        pixels[at + 2] = tone.encode(texel[2]);
        pixels[at + 3] = tone_mapped_alpha(alpha);
    }

    image::RgbaImage::from_raw(width, height, pixels)
}

/// Coverage as an 8-bit level, no tone curve: non-finite -> `0`; else
/// `(alpha.clamp(0.0, 1.0) * 255.0 + 0.5) as u8`.
///
/// WHY no curve: coverage is not light; a transfer on alpha would make a translucent picture fade
/// differently from its neighbours. Same float mapping as `src/readers/dds_image.rs::sample_alpha`
/// (`narrow_float`).
pub(super) fn tone_mapped_alpha(alpha: f32) -> u8 {
    if !alpha.is_finite() {
        return 0;
    }

    (alpha.clamp(0.0, 1.0) * 255.0 + 0.5) as u8
}

/// Copy an RGBA byte slice into a new BGRA buffer: `r`/`b` swapped per 4-byte pixel, trailing
/// partial pixel copied unchanged (`rgba_to_bgra_in_place` on a fresh copy).
///
/// Test/helper API: re-exported only under `#[cfg(test)]` at `src/ui/preview_window.rs`; production
/// readers convert in place (`#[cfg_attr(not(test), allow(dead_code))]` covers non-test builds).
#[cfg_attr(not(test), allow(dead_code))]
pub(crate) fn rgba_to_bgra(rgba: &[u8]) -> Vec<u8> {
    let mut bgra = rgba.to_vec();
    rgba_to_bgra_in_place(&mut bgra);
    bgra
}

/// Swap red and blue of a straight-alpha RGBA-like buffer in place, one 4-byte pixel at a time
/// (`as_chunks_mut::<4>`); a trailing 0..3-byte remainder and the alpha byte are untouched.
///
/// WHY in place: a 4K frame peaks one full frame allocation lower than converting into a second
/// buffer; readers and animation decoders that own their bytes call this (`rgba_to_bgra` is the
/// owning-copy form).
pub(crate) fn rgba_to_bgra_in_place(pixels: &mut [u8]) {
    for pixel in pixels.as_chunks_mut::<4>().0 {
        pixel.swap(0, 2);
    }
}

/// Checkerboard square colour `(r, g, b)` at `(x, y)`: 16 px squares, light `(224, 224, 224)`
/// when `(x / 16 + y / 16)` is even, dark `(144, 144, 144)` otherwise.
/// UNIT: `(x, y)` in the caller's pixel grid: frame coordinates in `compose_preview_row`, band
/// coordinates in `media_data.rs::fill_backdrop_span` and `paint.rs::write_sampled_pixel`.
pub(super) fn checkerboard_color(x: u32, y: u32) -> (u8, u8, u8) {
    if ((x / 16) + (y / 16)).is_multiple_of(2) {
        (224, 224, 224)
    } else {
        (144, 144, 144)
    }
}

/// Compose straight-alpha BGRA `bgra` into `out` (BGRA, top-down) over `background`, for the
/// hover preview and taskbar still capture (the pinned band uses
/// `src/ui/preview_window/paint.rs::compose_preview_pixels_into_band`, which passes
/// `claim_the_empty = true`).
///
/// CONTRACT: writes rows of `out[..expected]` (`expected = width * height * 4`); no-op when
/// `width == 0` or `out.len() < expected`. If `opaque && usable >= expected` copies
/// `bgra[..expected]` directly: at alpha 255 both the Transparent premultiply and the backdrop
/// blends are identity, so the copy skips a division per channel (`ImageFrame::opaque`). Otherwise
/// every whole row goes through `compose_preview_row(..., claim_the_empty = false)` with frame
/// coordinates `(x, y)`: with `Transparent`, pixels of alpha 0 stay `[0, 0, 0, 0]` (click-through
/// over the listing); with Black/White/Checkerboard the backdrop is opaque.
///
/// GOTCHA: a short source (`usable = bgra.len() / 4 * 4 < expected`) zero-fills only
/// `out[usable..expected]`; rows past the source's last whole row are not composed, and the bytes
/// of a partial row before `usable` keep whatever `out` held.
pub(super) fn compose_preview_pixels_into(
    bgra: &[u8],
    width: u32,
    height: u32,
    background: TransparentBackground,
    opaque: bool,
    out: &mut [u8],
) {
    let width = width as usize;
    let expected = width * height as usize * 4;
    if width == 0 || out.len() < expected {
        return;
    }

    // Short source: zero-fill the missing tail (see the GOTCHA above).
    let usable = bgra.len() / 4 * 4;
    if usable < expected {
        out[usable..expected].fill(0);
    }

    if opaque && usable >= expected {
        out[..expected].copy_from_slice(&bgra[..expected]);
        return;
    }

    let row_bytes = width * 4;
    for (y, (src_row, dst_row)) in bgra
        .chunks_exact(row_bytes)
        .zip(out[..expected].chunks_exact_mut(row_bytes))
        .enumerate()
    {
        compose_preview_row(src_row, dst_row, background, 0, y as u32, false);
    }
}

/// `compose_preview_pixels_into` for a `FrameBox` of a frame: `bgra` holds `area.bytes()` bytes of
/// the frame's box, and `area` gives both the destination origin in `out` (`out_width` BGRA
/// stride) and the frame coordinates used to place checkerboard squares.
///
/// CONTRACT: no-op when `area.width == 0`, `area.height == 0`, or `bgra.len() < area.bytes()`.
/// Rows are composed with `compose_preview_row(..., x_offset = area.left, y = frame row,
/// claim_the_empty = false)`: the box is always blended, never the opaque fast path (it is a few
/// thousand pixels). A destination row outside `out` returns early, keeping earlier rows.
pub(super) fn compose_preview_block_into(
    bgra: &[u8],
    area: FrameBox,
    background: TransparentBackground,
    out: &mut [u8],
    out_width: u32,
) {
    let row_bytes = area.width as usize * 4;
    let out_row_bytes = out_width as usize * 4;
    let expected = area.bytes();

    if area.width == 0 || area.height == 0 || bgra.len() < expected {
        return;
    }

    for (y, src_row) in bgra[..expected].chunks_exact(row_bytes).enumerate() {
        let row = area.top as usize + y;
        let start = row * out_row_bytes + area.left as usize * 4;
        let Some(dst_row) = out.get_mut(start..start + row_bytes) else {
            return;
        };

        compose_preview_row(src_row, dst_row, background, area.left, row as u32, false);
    }
}

/// Copy a `FrameBox` out of `frame` (BGRA, `frame_width` stride) whole: `out` is cleared, resized
/// to `area.bytes()` zeroed, then filled row by row. Used for the corner spinner box before
/// overdraw (`paint.rs::render_layered_preview_at`).
/// CONTRACT: a source row outside `frame` returns early, leaving the remaining `out` rows zeroed.
pub(super) fn copy_frame_box_into(
    frame: &[u8],
    frame_width: u32,
    area: FrameBox,
    out: &mut Vec<u8>,
) {
    let row_bytes = area.width as usize * 4;
    let frame_row_bytes = frame_width as usize * 4;
    out.clear();
    out.resize(area.bytes(), 0);

    for y in 0..area.height as usize {
        let from = (area.top as usize + y) * frame_row_bytes + area.left as usize * 4;
        let Some(source) = frame.get(from..from + row_bytes) else {
            return;
        };

        out[y * row_bytes..(y + 1) * row_bytes].copy_from_slice(source);
    }
}

/// Compose one straight-alpha BGRA row `src_row` into `dst_row` over `background`.
///
/// `claim_the_empty` only matters for `TransparentBackground::Transparent`. A pinned band passes
/// `true` (`src/ui/preview_window/paint.rs::compose_preview_pixels_into_band`): alpha-0 pixels
/// become `[1, 1, 1, 1]`, the least coverage that still hit-tests as the pin's band
/// (`claim_the_holes`, `fill_band_hit_testable`), so presses do not fall through to the listing
/// behind the pin. A hover preview passes `false` (`compose_preview_pixels_into`,
/// `compose_preview_block_into`): alpha-0 pixels stay `[0, 0, 0, 0]`, so clicks reach the listing
/// under the hover.
///
/// CONTRACT: `Transparent` premultiplies `b`/`g`/`r` by alpha (`(c * a + 127) / 255`) and keeps
/// alpha; Black/White/Checkerboard blend over the opaque backdrop via `blend_pixel_over` (alpha
/// 255). UNIT: `(x + x_offset, y)` is the pixel's frame coordinate for checkerboard squares
/// (`x_offset` is 0 for a whole frame, `area.left` for a box).
pub(super) fn compose_preview_row(
    src_row: &[u8],
    dst_row: &mut [u8],
    background: TransparentBackground,
    x_offset: u32,
    y: u32,
    claim_the_empty: bool,
) {
    match background {
        TransparentBackground::Transparent => {
            for (px, dst) in src_row
                .as_chunks::<4>()
                .0
                .iter()
                .zip(dst_row.as_chunks_mut::<4>().0.iter_mut())
            {
                let b = px[0] as u32;
                let g = px[1] as u32;
                let r = px[2] as u32;
                let a = px[3] as u32;

                // Claim empty pixels as [1, 1, 1, 1] (premultiplied BGRA, alpha 1/255): a layered
                // window is hit-tested by pixel coverage, so a zero-alpha pixel drops presses
                // through the pin's band. Over a backdrop this reads as `backdrop * 254/255 + 1`,
                // one 8-bit step from the backdrop (`fill_band_hit_testable`).
                if a == 0 && claim_the_empty {
                    *dst = [1, 1, 1, 1];
                    continue;
                }

                dst[0] = ((b * a + 127) / 255) as u8;
                dst[1] = ((g * a + 127) / 255) as u8;
                dst[2] = ((r * a + 127) / 255) as u8;
                dst[3] = a as u8;
            }
        }
        // WHY arm-per-background: `background` is matched once per row call, not per pixel (a
        // per-pixel match was a branch on every pixel of every animation frame).
        TransparentBackground::Black => {
            for (px, dst) in src_row
                .as_chunks::<4>()
                .0
                .iter()
                .zip(dst_row.as_chunks_mut::<4>().0.iter_mut())
            {
                blend_pixel_over(px, dst, 0, 0, 0);
            }
        }
        TransparentBackground::White => {
            for (px, dst) in src_row
                .as_chunks::<4>()
                .0
                .iter()
                .zip(dst_row.as_chunks_mut::<4>().0.iter_mut())
            {
                blend_pixel_over(px, dst, 255, 255, 255);
            }
        }
        TransparentBackground::Checkerboard => {
            for (x, (px, dst)) in src_row
                .as_chunks::<4>()
                .0
                .iter()
                .zip(dst_row.as_chunks_mut::<4>().0.iter_mut())
                .enumerate()
            {
                // Squares follow the frame coordinate, not the box/row-local index: `x_offset`
                // maps a box column to its frame position.
                let (r, g, b) = checkerboard_color(x as u32 + x_offset, y);
                blend_pixel_over(px, dst, b as u32, g as u32, r as u32);
            }
        }
    }
}

/// One straight-alpha BGRA pixel blended over an opaque `bg_b`/`bg_g`/`bg_r` backdrop (BGRA
/// order), rounded `(c * a + bg * (255 - a) + 127) / 255`; output alpha is always `255` and
/// `dst`'s prior contents are ignored.
#[inline]
pub(super) fn blend_pixel_over(px: &[u8], dst: &mut [u8], bg_b: u32, bg_g: u32, bg_r: u32) {
    let a = px[3] as u32;
    let inv_a = 255 - a;

    dst[0] = ((px[0] as u32 * a + bg_b * inv_a + 127) / 255) as u8;
    dst[1] = ((px[1] as u32 * a + bg_g * inv_a + 127) / 255) as u8;
    dst[2] = ((px[2] as u32 * a + bg_r * inv_a + 127) / 255) as u8;
    dst[3] = 255;
}

/// Scale factor for a preview of `(orig_width, orig_height)` inside `(room_width, room_height)`
/// under `preview_scale`: `min(target_scale.unwrap_or(fit), fit) * fit_share`, where
/// `fit = min(room_width / orig_width, room_height / orig_height)`.
///
/// Single source for `scale_dimensions` and the position-mode trials in
/// `src/ui/preview_window/layout.rs`, so the planned and drawn scales cannot drift.
/// GOTCHA: `Percent(n)` is capped at `fit`, but `FitToScreenReduced(n)` multiplies the fit after
/// the cap and can exceed the room when hand-edited above 100 (`n` sanitized to 1..=1000).
/// UNIT: ratio (`1.0` = original pixel size).
pub(super) fn scale_in_room(
    room_width: f32,
    room_height: f32,
    orig_width: f32,
    orig_height: f32,
    preview_scale: PreviewScale,
) -> f32 {
    let fit_scale = (room_width / orig_width).min(room_height / orig_height);

    // Percent is capped at fit so it never clips; `fit_share` (`FitToScreenReduced`) multiplies
    // the fit afterwards (may exceed 1.0 for a hand-edited >100 value).
    let scale = match preview_scale.target_scale() {
        Some(target_scale) => target_scale.min(fit_scale),
        None => fit_scale,
    };

    scale * preview_scale.fit_share()
}

/// Scale `(orig_width, orig_height)` by `scale_in_room` for the given `(max_width, max_height)`
/// room and round to integer pixels.
///
/// CONTRACT: each axis is `round(orig * scale)` clamped to `1..=max(axis).max(1)`, so the result
/// never exceeds the room and is never zero. UNIT: integer pixels.
pub(super) fn scale_dimensions(
    orig_width: u32,
    orig_height: u32,
    max_width: u32,
    max_height: u32,
    preview_scale: PreviewScale,
) -> (u32, u32) {
    let scale = scale_in_room(
        max_width as f32,
        max_height as f32,
        orig_width as f32,
        orig_height as f32,
        preview_scale,
    );

    // Rounded so a fit scale lands on the room edge, then clamped so float error cannot produce 0
    // or push the preview past the screen edge.
    let new_width = (orig_width as f32 * scale)
        .round()
        .clamp(1.0, max_width.max(1) as f32) as u32;
    let new_height = (orig_height as f32 * scale)
        .round()
        .clamp(1.0, max_height.max(1) as f32) as u32;

    (new_width, new_height)
}

/// Filter for resizing an animation frame to `(target_width, target_height)`: `Triangle` when
/// either target axis enlarges the source, else `Nearest`.
/// WHY: animation frames stream continuously, so shrinking takes the cheap filter and enlarging
/// uses the smoother one to avoid blocky previews.
pub(super) fn frame_resize_filter(
    orig_width: u32,
    orig_height: u32,
    target_width: u32,
    target_height: u32,
) -> image::imageops::FilterType {
    if target_width > orig_width || target_height > orig_height {
        image::imageops::FilterType::Triangle
    } else {
        image::imageops::FilterType::Nearest
    }
}

/// Turn one composited GIF canvas frame into a BGRA `ImageFrame` at `(target_width,
/// target_height)` with `delay_ms`. `canvas` is RGBA, `gif_width * gif_height * 4` bytes.
///
/// CONTRACT: resizes with `frame_resize_filter` when the target differs from the canvas size,
/// then swaps RGBA -> BGRA in place; returns `None` only when resizing and `canvas`'s length does
/// not match `gif_width * gif_height * 4` (`RgbaImage::from_raw` fails). At equal size the copy
/// is returned without a length check. `file_index` is 0; callers set it.
pub(super) fn decode_gif_frame_to_image(
    canvas: &[u8],
    gif_width: u32,
    gif_height: u32,
    target_width: u32,
    target_height: u32,
    delay_ms: u32,
) -> Option<ImageFrame> {
    let mut scaled = if target_width != gif_width || target_height != gif_height {
        let img = image::RgbaImage::from_raw(gif_width, gif_height, canvas.to_vec())?;
        let resized = image::imageops::resize(
            &img,
            target_width,
            target_height,
            frame_resize_filter(gif_width, gif_height, target_width, target_height),
        );
        resized.into_raw()
    } else {
        canvas.to_vec()
    };

    rgba_to_bgra_in_place(&mut scaled);

    Some(ImageFrame::new(
        scaled,
        target_width,
        target_height,
        delay_ms,
    ))
}

/// Rectangle of a GIF canvas covered by one frame: `left`/`top`/`width`/`height` in canvas
/// pixels, clamped to the canvas (a frame extending past the canvas paints only the inside part).
#[derive(Clone, Copy)]
struct GifRect {
    left: usize,
    top: usize,
    width: usize,
    height: usize,
}

/// GIF canvas shared by the player (`load_animated_gif`) and the pin index
/// (`src/ui/preview_window/pin_index.rs::walk_animated_gif`), with per-frame disposal so both
/// roads composite the file identically.
///
/// INVARIANT: `pixels` is RGBA (4 bytes per pixel), transparent where nothing is painted; `saved`
/// holds the rect under the last `DisposalMethod::Previous` frame.
///
/// GOTCHA: disposal is mandatory: `Keep`/`Any` leaves the frame's rect, `Background` clears it to
/// transparent, `Previous` restores the saved rect; ignoring it trails every frame over the last.
pub(super) struct GifCanvas {
    width: u32,
    height: u32,
    /// The canvas itself: RGBA, 4 bytes per pixel, transparent where nothing is painted.
    pixels: Vec<u8>,
    /// Pre-frame backup of the frame's clamped rect for `DisposalMethod::Previous`, row-major
    /// RGBA; filled by `composite` only when that frame asks `Previous` (stale bytes otherwise).
    saved: Vec<u8>,
}

impl GifCanvas {
    /// Canvas of the GIF's own size, or `None` when `width * height * 4` exceeds the live decode
    /// budget (`src/config/config/defaults.rs::frame_bytes_within_budget`). Canvas starts
    /// transparent.
    pub(super) fn new(width: u32, height: u32) -> Option<Self> {
        let bytes = frame_bytes_within_budget(width, height, 4)?;

        Some(Self {
            width,
            height,
            pixels: vec![0u8; bytes],
            saved: Vec::new(),
        })
    }

    /// Current canvas RGBA (`width * height * 4` bytes), the source `decode_gif_frame_to_image`
    /// scales from; valid until the next `composite`/`dispose`.
    pub(super) fn pixels(&self) -> &[u8] {
        &self.pixels
    }

    /// Paint `frame` onto the canvas at its clamped rect, copying only pixels with alpha != 0 (so
    /// transparent pixels keep what is under them). For a well-formed buffer with
    /// `frame.dispose == Previous`, first saves the canvas rect under the frame into `saved`.
    /// CONTRACT: a `frame.buffer` shorter than `frame.width * frame.height * 4` paints nothing and
    /// clears `saved`, so a following `Previous` dispose clears the rect to transparent.
    pub(super) fn composite(&mut self, frame: &gif::Frame) {
        let rect = self.rect_of(frame);
        if rect.width == 0 || rect.height == 0 {
            return;
        }

        let frame_width = frame.width as usize;
        let frame_height = frame.height as usize;
        // Truncated frame buffer: paint nothing and clear `saved`; a later `Previous` dispose then
        // falls back to transparent (`dispose`) rather than restoring another frame's picture.
        if frame.buffer.len() < frame_width * frame_height * 4 {
            self.saved.clear();
            return;
        }

        let row_bytes = rect.width * 4;
        if frame.dispose == gif::DisposalMethod::Previous {
            self.saved.clear();
            self.saved.reserve(row_bytes * rect.height);
            for row in 0..rect.height {
                let start = ((rect.top + row) * self.width as usize + rect.left) * 4;
                self.saved
                    .extend_from_slice(&self.pixels[start..start + row_bytes]);
            }
        }

        for row in 0..rect.height {
            let src_row = row * frame_width * 4;
            let dst_row = ((rect.top + row) * self.width as usize + rect.left) * 4;
            for column in 0..rect.width {
                let src = src_row + column * 4;
                // GIF transparent index (alpha 0) leaves the canvas pixel untouched, carrying
                // forward what is under it (the previous frame's content).
                if frame.buffer[src + 3] == 0 {
                    continue;
                }
                let dst = dst_row + column * 4;
                self.pixels[dst..dst + 4].copy_from_slice(&frame.buffer[src..src + 4]);
            }
        }
    }

    /// Apply `frame.dispose` after the frame was shown: `Keep`/`Any` no-op, `Background` clears
    /// the frame's clamped rect to transparent (0), `Previous` restores `saved` row by row; a row
    /// missing from `saved` is cleared to transparent (`get(..)` is `None`).
    pub(super) fn dispose(&mut self, frame: &gif::Frame) {
        let rect = self.rect_of(frame);
        if rect.width == 0 || rect.height == 0 {
            return;
        }

        let row_bytes = rect.width * 4;
        match frame.dispose {
            gif::DisposalMethod::Any | gif::DisposalMethod::Keep => {}
            gif::DisposalMethod::Background => {
                for row in 0..rect.height {
                    let start = ((rect.top + row) * self.width as usize + rect.left) * 4;
                    self.pixels[start..start + row_bytes].fill(0);
                }
            }
            gif::DisposalMethod::Previous => {
                for row in 0..rect.height {
                    let start = ((rect.top + row) * self.width as usize + rect.left) * 4;
                    let from = row * row_bytes;
                    match self.saved.get(from..from + row_bytes) {
                        // A canvas starts transparent, so a frame that saved nothing (e.g. the
                        // first frame asking for `Previous`) is restored to transparent.
                        Some(saved) => {
                            self.pixels[start..start + row_bytes].copy_from_slice(saved);
                        }
                        None => self.pixels[start..start + row_bytes].fill(0),
                    }
                }
            }
        }
    }

    /// Frame's clamped canvas rect; `left`/`top` clamp to canvas width/height and `width`/`height`
    /// to the remaining extent (zero when the frame starts past the canvas).
    fn rect_of(&self, frame: &gif::Frame) -> GifRect {
        let (canvas_width, canvas_height) = (self.width as usize, self.height as usize);
        let left = (frame.left as usize).min(canvas_width);
        let top = (frame.top as usize).min(canvas_height);

        GifRect {
            left,
            top,
            width: (frame.width as usize).min(canvas_width - left),
            height: (frame.height as usize).min(canvas_height - top),
        }
    }
}
