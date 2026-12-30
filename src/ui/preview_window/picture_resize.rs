//! Streaming Triangle resampler for 8-bit pictures: same bytes as `image::imageops::resize`
//! (`FilterType::Triangle`) -> `into_rgba8` -> BGRA swap, without the `Rgba32FImage` intermediate.
//!
//! `image::imageops::resize` builds a `Rgba32FImage` of `source_width x target_height` (16 b/px):
//! a 24 MP photo (6000x4000) into a 2160x1440 preview allocates ~131.8 MiB of floats to produce
//! an 11.9 MiB frame; a 108 MP one ~263.7 MiB beside its ~309 MiB decode (measured; MiB). Here
//! one destination row is produced at a time: vertical pass in one `source_width x 4` f32 row
//! buffer (93.75 KiB at 6000 px wide), horizontal pass writes straight into the BGRA frame, so
//! peak = decoded picture + frame.
//!
//! PARITY: same Triangle weights, same two passes in the same order, same f32 accumulation and
//! rounding (`clamp_round` matches `image`'s `FloatNearest` u8 conversion; see parity tests at
//! the bottom). 8-bit variants (Rgb8/Rgba8/Luma8/LumaA8) take this road; 16-bit variants fall
//! back to `image::DynamicImage::resize_exact` in `resize_picture_to_bgra`. Float HDR
//! (Rgb32F/Rgba32F) is tone-mapped to `Rgba8` before resizing
//! (`src/ui/preview_window/pixels.rs::tone_mapped_image` in `load.rs::sized_picture`), so it
//! also takes the 8-bit road; a float image passed directly to the resizers falls back to
//! `image`.

use super::*;

/// `MODE` selectors for `resample_triangle`/`output_pixel`: 0 RGB->BGRA opaque, 1 RGBA->BGRA,
/// 2 luma->BGRA opaque, 3 luma+alpha->BGRA, 4 keep four channels in order (RGBA or BGRA).
const OUT_BGRA_RGB: u8 = 0;
const OUT_BGRA_RGBA: u8 = 1;
const OUT_BGRA_LUMA: u8 = 2;
const OUT_BGRA_LUMA_ALPHA: u8 = 3;
const OUT_SAME_FOUR: u8 = 4;

/// One destination pixel's source span: `first` source index and per-source weights normalised
/// to sum 1.0 (in increasing source order, `weights[i]` for `first + i`).
struct Span {
    first: u32,
    weights: Vec<f32>,
}

/// Triangle spans mapping `source` -> `target` px, matching `image` 0.25.10
/// `imageops::sample::{vertical_sample,horizontal_sample}`: `ratio = source/target`,
/// `sratio = max(1, ratio)`, support `sratio`, `input = (out + 0.5) * ratio`, clamped
/// `left`/`right` (`left` in `0..source-1`, `right` in `left+1..=source`), kernel
/// `1 - |(i - (input - 0.5)) / sratio|`, weights divided by the f32 sum in `i` order.
/// CONTRACT: weight order and sum must match exactly for byte parity.
fn spans(source: u32, target: u32) -> Vec<Span> {
    let ratio = source as f32 / target as f32;
    let sratio = if ratio < 1.0 { 1.0 } else { ratio };
    let src_support = 1.0 * sratio;
    let mut spans = Vec::with_capacity(target as usize);

    for out in 0..target {
        let input = (out as f32 + 0.5) * ratio;
        let left = (input - src_support).floor() as i64;
        let left = left.clamp(0, source as i64 - 1) as u32;
        let right = (input + src_support).ceil() as i64;
        let right = right.clamp(left as i64 + 1, source as i64) as u32;
        let input = input - 0.5;

        let mut weights = Vec::with_capacity((right - left) as usize);
        let mut sum = 0.0f32;
        for i in left..right {
            let x = (i as f32 - input) / sratio;
            let w = if x.abs() < 1.0 { 1.0 - x.abs() } else { 0.0 };
            weights.push(w);
            sum += w;
        }
        for w in weights.iter_mut() {
            *w /= sum;
        }

        spans.push(Span {
            first: left,
            weights,
        });
    }

    spans
}

/// UNIT: clamp f32 to `0..=255` then `f32::round` (half away from zero) cast to u8, matching
/// `image`'s `FloatNearest` u8 conversion.
#[inline(always)]
fn clamp_round(value: f32) -> u8 {
    value.clamp(0.0, 255.0).round() as u8
}

/// Vertical pass contribution for one source row into a four-f32-per-column buffer (one entry
/// per source column): adds source row `y` * `weight` for `CHANNELS` interleaved channels
/// (`1`, `2`, `3`, else `4`).
/// INVARIANT: callers call in increasing source-row order; this matches `image`'s
/// `vertical_sample` per-column accumulation order (needed for byte parity).
fn add_source_row<const CHANNELS: usize>(
    row_buffer: &mut [f32],
    source: &[u8],
    stride: usize,
    y: u32,
    weight: f32,
) {
    let row = &source[y as usize * stride..][..stride];
    match CHANNELS {
        1 => {
            for (column, &sample) in row.iter().enumerate() {
                row_buffer[column * 4] += sample as f32 * weight;
            }
        }
        2 => {
            for (column, sample) in row.as_chunks::<2>().0.iter().enumerate() {
                let at = column * 4;
                row_buffer[at] += sample[0] as f32 * weight;
                row_buffer[at + 1] += sample[1] as f32 * weight;
            }
        }
        3 => {
            for (column, sample) in row.as_chunks::<3>().0.iter().enumerate() {
                let at = column * 4;
                row_buffer[at] += sample[0] as f32 * weight;
                row_buffer[at + 1] += sample[1] as f32 * weight;
                row_buffer[at + 2] += sample[2] as f32 * weight;
            }
        }
        _ => {
            for (column, sample) in row.as_chunks::<4>().0.iter().enumerate() {
                let at = column * 4;
                row_buffer[at] += sample[0] as f32 * weight;
                row_buffer[at + 1] += sample[1] as f32 * weight;
                row_buffer[at + 2] += sample[2] as f32 * weight;
                row_buffer[at + 3] += sample[3] as f32 * weight;
            }
        }
    }
}

/// Resample an 8-bit `CHANNELS`-interleaved picture to `width x height` as `MODE`
/// (`output_pixel`) with `image::imageops::resize(..., FilterType::Triangle)` arithmetic (see
/// module doc). Returns an empty `Vec` if any dimension is 0.
fn resample_triangle<const CHANNELS: usize, const MODE: u8>(
    source: &[u8],
    source_width: u32,
    source_height: u32,
    width: u32,
    height: u32,
) -> Vec<u8> {
    if width == 0 || height == 0 || source_width == 0 || source_height == 0 {
        return Vec::new();
    }

    let rows = spans(source_height, height);
    let columns = spans(source_width, width);
    let stride = source_width as usize * CHANNELS;
    let mut row_buffer = vec![0.0f32; source_width as usize * 4];
    let mut out = vec![0u8; width as usize * height as usize * 4];
    let out_row = width as usize * 4;

    for (y, row_span) in rows.iter().enumerate() {
        row_buffer.fill(0.0);
        for (index, &weight) in row_span.weights.iter().enumerate() {
            add_source_row::<CHANNELS>(
                &mut row_buffer,
                source,
                stride,
                row_span.first + index as u32,
                weight,
            );
        }

        let row_out = &mut out[y * out_row..(y + 1) * out_row];
        write_sampled_row::<MODE>(&row_buffer, &columns, row_out);
    }

    out
}

/// Map one destination pixel's clamp-rounded `[a, b, c, d]` per `MODE` (see `OUT_*`): RGB/RGBA
/// modes swap R/B to BGRA (`[c, b, a, 255]` / `[c, b, a, d]`), luma modes replicate `a` over
/// RGB, `OUT_SAME_FOUR` keeps order; matches `image` + `into_rgba8` + BGRA swap.
#[inline(always)]
fn output_pixel<const MODE: u8>([a, b, c, d]: [u8; 4]) -> [u8; 4] {
    match MODE {
        OUT_BGRA_RGB => [c, b, a, 255],
        OUT_BGRA_RGBA => [c, b, a, d],
        OUT_BGRA_LUMA => [a, a, a, 255],
        OUT_BGRA_LUMA_ALPHA => [a, a, a, b],
        _ => [a, b, c, d],
    }
}

/// Horizontal pass for one destination row: `row_buffer` holds four f32 channels per oriented
/// source column (already vertically weighted); `columns` gives each destination pixel's span.
/// Accumulates weights in increasing source-column order like `horizontal_sample`, then
/// `clamp_round`s and writes `output_pixel::<MODE>` BGRA into `row_out`.
fn write_sampled_row<const MODE: u8>(row_buffer: &[f32], columns: &[Span], row_out: &mut [u8]) {
    for (x, column_span) in columns.iter().enumerate() {
        let mut t0 = 0.0f32;
        let mut t1 = 0.0f32;
        let mut t2 = 0.0f32;
        let mut t3 = 0.0f32;
        for (index, &weight) in column_span.weights.iter().enumerate() {
            let at = (column_span.first as usize + index) * 4;
            t0 += row_buffer[at] * weight;
            t1 += row_buffer[at + 1] * weight;
            t2 += row_buffer[at + 2] * weight;
            t3 += row_buffer[at + 3] * weight;
        }
        let pixel = output_pixel::<MODE>([
            clamp_round(t0),
            clamp_round(t1),
            clamp_round(t2),
            clamp_round(t3),
        ]);
        row_out[x * 4..x * 4 + 4].copy_from_slice(&pixel);
    }
}

/// Inverse EXIF orientation map: oriented `(xo, yo)` -> stored `(sx, sy)` in a `width x height`
/// picture (`width`/`height` are stored dimensions; 2..=8, else identity). Mirrors the `image`
/// ops in `src/ui/preview_window/load.rs::oriented_image`: 2 fliph, 3 rotate180, 4 flipv,
/// 5 rotate90+fliph, 6 rotate90, 7 rotate90+flipv, 8 rotate270; 5..=8 transpose axes.
#[inline(always)]
fn oriented_to_stored(xo: u32, yo: u32, width: u32, height: u32, orientation: u8) -> (u32, u32) {
    match orientation {
        2 => (width - 1 - xo, yo),
        3 => (width - 1 - xo, height - 1 - yo),
        4 => (xo, height - 1 - yo),
        5 => (yo, xo),
        6 => (yo, height - 1 - xo),
        7 => (width - 1 - yo, height - 1 - xo),
        8 => (width - 1 - yo, xo),
        _ => (xo, yo),
    }
}

/// Add one stored row into the oriented row buffer with `weight`, mapping oriented column `xo`
/// to stored column `width - 1 - xo` when `flip_x` (orientations 2|3) else `xo`.
/// INVARIANT: caller visits vertical weights in increasing oriented-row (`yo`) order, so each
/// buffer column is summed in the same order as `vertical_sample` on the oriented picture
/// (stored rows run in reverse when `flip_y`, orientations 3|4).
fn add_oriented_row<const CHANNELS: usize>(
    row_buffer: &mut [f32],
    row: &[u8],
    width: u32,
    weight: f32,
    flip_x: bool,
) {
    let width = width as usize;
    let at = |xo: usize| if flip_x { width - 1 - xo } else { xo };
    match CHANNELS {
        1 => {
            for xo in 0..width {
                row_buffer[xo * 4] += row[at(xo)] as f32 * weight;
            }
        }
        2 => {
            for xo in 0..width {
                let sample = at(xo) * 2;
                let into = xo * 4;
                row_buffer[into] += row[sample] as f32 * weight;
                row_buffer[into + 1] += row[sample + 1] as f32 * weight;
            }
        }
        3 => {
            for xo in 0..width {
                let sample = at(xo) * 3;
                let into = xo * 4;
                row_buffer[into] += row[sample] as f32 * weight;
                row_buffer[into + 1] += row[sample + 1] as f32 * weight;
                row_buffer[into + 2] += row[sample + 2] as f32 * weight;
            }
        }
        _ => {
            for xo in 0..width {
                let sample = at(xo) * 4;
                let into = xo * 4;
                row_buffer[into] += row[sample] as f32 * weight;
                row_buffer[into + 1] += row[sample + 1] as f32 * weight;
                row_buffer[into + 2] += row[sample + 2] as f32 * weight;
                row_buffer[into + 3] += row[sample + 3] as f32 * weight;
            }
        }
    }
}

/// Resample an 8-bit `CHANNELS` picture to oriented `width x height` as `MODE` in one streaming
/// pass: `resample_triangle`'s Triangle filter reading stored pixels through the inverse
/// orientation map, no rotated copy.
/// ORDER: zero dimension -> empty `Vec`; target == oriented size -> `copy_oriented_to_bgra`
/// (no float pass); orientations 1..=4 -> vertical span then `add_oriented_row` (flips per
/// `oriented_to_stored`); 5..=8 (transposed) -> per oriented column sum stored columns in
/// increasing `yo` order, then `write_sampled_row`. Peak = stored decode + output frame.
fn resample_oriented_triangle<const CHANNELS: usize, const MODE: u8>(
    source: &[u8],
    source_width: u32,
    source_height: u32,
    orientation: u8,
    width: u32,
    height: u32,
) -> Vec<u8> {
    if width == 0 || height == 0 || source_width == 0 || source_height == 0 {
        return Vec::new();
    }

    let transposed = (5..=8).contains(&orientation);
    let (oriented_width, oriented_height) = if transposed {
        (source_height, source_width)
    } else {
        (source_width, source_height)
    };
    if width == oriented_width && height == oriented_height {
        return copy_oriented_to_bgra::<CHANNELS, MODE>(
            source,
            source_width,
            source_height,
            orientation,
            oriented_width,
            oriented_height,
        );
    }

    let rows = spans(oriented_height, height);
    let columns = spans(oriented_width, width);
    let stride = source_width as usize * CHANNELS;
    let mut row_buffer = vec![0.0f32; oriented_width as usize * 4];
    let mut out = vec![0u8; width as usize * height as usize * 4];
    let out_row = width as usize * 4;

    if !transposed {
        let flip_x = matches!(orientation, 2 | 3);
        let flip_y = matches!(orientation, 3 | 4);
        for (y, row_span) in rows.iter().enumerate() {
            row_buffer.fill(0.0);
            for (index, &weight) in row_span.weights.iter().enumerate() {
                let yo = row_span.first + index as u32;
                let sy = if flip_y { source_height - 1 - yo } else { yo };
                let row = &source[sy as usize * stride..][..stride];
                add_oriented_row::<CHANNELS>(&mut row_buffer, row, oriented_width, weight, flip_x);
            }
            write_sampled_row::<MODE>(
                &row_buffer,
                &columns,
                &mut out[y * out_row..(y + 1) * out_row],
            );
        }
    } else {
        // Transposed orientations (5..=8): oriented column xo is stored row sy (flip_sy 6|7);
        // the vertical sum over oriented rows yo reads stored columns sx (flip_sx 7|8) of that
        // row in increasing yo order, matching vertical_sample's i order; each stored row is
        // touched once per output row.
        let flip_sx = matches!(orientation, 7 | 8);
        let flip_sy = matches!(orientation, 6 | 7);
        for (y, row_span) in rows.iter().enumerate() {
            row_buffer.fill(0.0);
            for xo in 0..oriented_width {
                let sy = if flip_sy { source_height - 1 - xo } else { xo };
                let row = &source[sy as usize * stride..][..stride];
                let mut t0 = 0.0f32;
                let mut t1 = 0.0f32;
                let mut t2 = 0.0f32;
                let mut t3 = 0.0f32;
                for (index, &weight) in row_span.weights.iter().enumerate() {
                    let yo = row_span.first + index as u32;
                    let sx = if flip_sx { source_width - 1 - yo } else { yo };
                    let sample = &row[sx as usize * CHANNELS..];
                    match CHANNELS {
                        1 => t0 += sample[0] as f32 * weight,
                        2 => {
                            t0 += sample[0] as f32 * weight;
                            t1 += sample[1] as f32 * weight;
                        }
                        3 => {
                            t0 += sample[0] as f32 * weight;
                            t1 += sample[1] as f32 * weight;
                            t2 += sample[2] as f32 * weight;
                        }
                        _ => {
                            t0 += sample[0] as f32 * weight;
                            t1 += sample[1] as f32 * weight;
                            t2 += sample[2] as f32 * weight;
                            t3 += sample[3] as f32 * weight;
                        }
                    }
                }
                let at = xo as usize * 4;
                row_buffer[at] = t0;
                row_buffer[at + 1] = t1;
                row_buffer[at + 2] = t2;
                row_buffer[at + 3] = t3;
            }
            write_sampled_row::<MODE>(
                &row_buffer,
                &columns,
                &mut out[y * out_row..(y + 1) * out_row],
            );
        }
    }

    out
}

/// Oriented picture resampled to its own size: copy every pixel through `oriented_to_stored`
/// into the `MODE` output with no float pass. `width`/`height` are the oriented dimensions;
/// matches `into_rgba8` + BGRA swap on the rotated picture.
fn copy_oriented_to_bgra<const CHANNELS: usize, const MODE: u8>(
    source: &[u8],
    source_width: u32,
    source_height: u32,
    orientation: u8,
    width: u32,
    height: u32,
) -> Vec<u8> {
    let mut out = vec![0u8; width as usize * height as usize * 4];
    for yo in 0..height {
        for xo in 0..width {
            let (sx, sy) = oriented_to_stored(xo, yo, source_width, source_height, orientation);
            let sample = &source[(sy as usize * source_width as usize + sx as usize) * CHANNELS..];
            let channels = match CHANNELS {
                1 => [sample[0], 0, 0, 0],
                2 => [sample[0], sample[1], 0, 0],
                3 => [sample[0], sample[1], sample[2], 0],
                _ => [sample[0], sample[1], sample[2], sample[3]],
            };
            let pixel = output_pixel::<MODE>(channels);
            let at = (yo as usize * width as usize + xo as usize) * 4;
            out[at..at + 4].copy_from_slice(&pixel);
        }
    }
    out
}

/// BGRA frame for an 8-bit `image::DynamicImage` resized to `width x height`: same bytes as
/// `DynamicImage::resize_exact(width, height, Triangle)` -> `into_rgba8` -> BGRA swap.
/// CONTRACT: Rgb8/Rgba8/Luma8/LumaA8 use `resample_triangle` (no float intermediate), with a
/// direct copy/swizzle when source == target; any other variant (16-bit, or float passed
/// directly) uses `resize_exact` + `into_rgba8` + `rgba_to_bgra_in_place`.
pub(crate) fn resize_picture_to_bgra(
    image: &image::DynamicImage,
    width: u32,
    height: u32,
) -> Vec<u8> {
    use image::DynamicImage;

    match image {
        DynamicImage::ImageRgb8(buffer) => {
            let (source_width, source_height) = buffer.dimensions();
            if (source_width, source_height) == (width, height) {
                let mut out = Vec::with_capacity(width as usize * height as usize * 4);
                for pixel in buffer.as_raw().as_chunks::<3>().0 {
                    out.extend_from_slice(&[pixel[2], pixel[1], pixel[0], 255]);
                }
                out
            } else {
                resample_triangle::<3, OUT_BGRA_RGB>(
                    buffer.as_raw(),
                    source_width,
                    source_height,
                    width,
                    height,
                )
            }
        }
        DynamicImage::ImageRgba8(buffer) => {
            let (source_width, source_height) = buffer.dimensions();
            if (source_width, source_height) == (width, height) {
                let mut out = Vec::with_capacity(width as usize * height as usize * 4);
                for pixel in buffer.as_raw().as_chunks::<4>().0 {
                    out.extend_from_slice(&[pixel[2], pixel[1], pixel[0], pixel[3]]);
                }
                out
            } else {
                resample_triangle::<4, OUT_BGRA_RGBA>(
                    buffer.as_raw(),
                    source_width,
                    source_height,
                    width,
                    height,
                )
            }
        }
        DynamicImage::ImageLuma8(buffer) => {
            let (source_width, source_height) = buffer.dimensions();
            if (source_width, source_height) == (width, height) {
                let mut out = Vec::with_capacity(width as usize * height as usize * 4);
                for &sample in buffer.as_raw() {
                    out.extend_from_slice(&[sample, sample, sample, 255]);
                }
                out
            } else {
                resample_triangle::<1, OUT_BGRA_LUMA>(
                    buffer.as_raw(),
                    source_width,
                    source_height,
                    width,
                    height,
                )
            }
        }
        DynamicImage::ImageLumaA8(buffer) => {
            let (source_width, source_height) = buffer.dimensions();
            if (source_width, source_height) == (width, height) {
                let mut out = Vec::with_capacity(width as usize * height as usize * 4);
                for pixel in buffer.as_raw().as_chunks::<2>().0 {
                    out.extend_from_slice(&[pixel[0], pixel[0], pixel[0], pixel[1]]);
                }
                out
            } else {
                resample_triangle::<2, OUT_BGRA_LUMA_ALPHA>(
                    buffer.as_raw(),
                    source_width,
                    source_height,
                    width,
                    height,
                )
            }
        }
        other => {
            let mut rgba = other
                .resize_exact(width, height, image::imageops::FilterType::Triangle)
                .into_rgba8()
                .into_raw();
            rgba_to_bgra_in_place(&mut rgba);
            rgba
        }
    }
}

/// BGRA frame for an 8-bit `image::DynamicImage`, turned per EXIF `orientation` and resized to
/// `width x height` in one pass (`resample_oriented_triangle`), without the native-size rotated
/// copy `oriented_image` makes.
/// ORDER: `orientation <= 1 || > 8` -> identity, delegates to `resize_picture_to_bgra`; 2..=8 ->
/// fused path. CONTRACT: `None` for a variant without a native 8-bit arm (16-bit; float if
/// passed directly); caller (`load.rs::sized_picture`) then does `oriented_image` +
/// `resize_picture_to_bgra`.
pub(crate) fn resize_picture_oriented_to_bgra(
    image: &image::DynamicImage,
    orientation: u8,
    width: u32,
    height: u32,
) -> Option<Vec<u8>> {
    use image::DynamicImage;

    if orientation <= 1 || orientation > 8 {
        return Some(resize_picture_to_bgra(image, width, height));
    }

    let buffer = match image {
        DynamicImage::ImageRgb8(buffer) => resample_oriented_triangle::<3, OUT_BGRA_RGB>(
            buffer.as_raw(),
            buffer.width(),
            buffer.height(),
            orientation,
            width,
            height,
        ),
        DynamicImage::ImageRgba8(buffer) => resample_oriented_triangle::<4, OUT_BGRA_RGBA>(
            buffer.as_raw(),
            buffer.width(),
            buffer.height(),
            orientation,
            width,
            height,
        ),
        DynamicImage::ImageLuma8(buffer) => resample_oriented_triangle::<1, OUT_BGRA_LUMA>(
            buffer.as_raw(),
            buffer.width(),
            buffer.height(),
            orientation,
            width,
            height,
        ),
        DynamicImage::ImageLumaA8(buffer) => resample_oriented_triangle::<2, OUT_BGRA_LUMA_ALPHA>(
            buffer.as_raw(),
            buffer.width(),
            buffer.height(),
            orientation,
            width,
            height,
        ),
        _ => return None,
    };
    Some(buffer)
}

/// Resize an `RgbaImage` to `width x height` with `image::imageops::resize(..., Triangle)`
/// parity and no float intermediate; exact-size returns `image.clone()` (what the crate's resize
/// answers). CONTRACT: output length `width * height * 4`; `from_raw` cannot fail on the
/// resampler's own length.
pub(crate) fn resize_rgba_image(
    image: &image::RgbaImage,
    width: u32,
    height: u32,
) -> image::RgbaImage {
    let (source_width, source_height) = image.dimensions();
    if (source_width, source_height) == (width, height) {
        return image.clone();
    }
    let pixels = resample_triangle::<4, OUT_SAME_FOUR>(
        image.as_raw(),
        source_width,
        source_height,
        width,
        height,
    );
    image::RgbaImage::from_raw(width, height, pixels)
        .expect("a resample of the source's own length")
}

/// Resize a 4-channel BGRA buffer to `width x height` via `resample_triangle::<4,
/// OUT_SAME_FOUR>` (channel order untouched; exact-size copies). Caller:
/// `src/ui/preview_window/pin_taskbar_mirror.rs::pin_picture_within_the_shells_box` avoids an
/// `RgbaImage` copy.
pub(crate) fn resize_bgra_pixels(
    pixels: &[u8],
    source_width: u32,
    source_height: u32,
    width: u32,
    height: u32,
) -> Vec<u8> {
    if (source_width, source_height) == (width, height) {
        return pixels.to_vec();
    }
    resample_triangle::<4, OUT_SAME_FOUR>(pixels, source_width, source_height, width, height)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Deterministic LCG bytes (seed `0x1234_5678`, multiplier `1_664_525`, increment
    /// `1_013_904_223`) for `width x height x channels`: random-looking so a weighting or rounding
    /// difference cannot hide in a flat patch.
    fn samples(width: u32, height: u32, channels: usize) -> Vec<u8> {
        let mut state = 0x1234_5678u32;
        (0..width as usize * height as usize * channels)
            .map(|_| {
                state = state.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
                (state >> 24) as u8
            })
            .collect()
    }

    /// Reference bytes of the old road: `DynamicImage::resize_exact(width, height, Triangle)`
    /// -> `into_rgba8` -> `rgba_to_bgra_in_place`.
    fn the_crates_bgra(image: &image::DynamicImage, width: u32, height: u32) -> Vec<u8> {
        let mut rgba = image
            .resize_exact(width, height, image::imageops::FilterType::Triangle)
            .into_rgba8()
            .into_raw();
        rgba_to_bgra_in_place(&mut rgba);
        rgba
    }

    #[test]
    fn the_streaming_triangle_resample_is_the_crates_own_bytes() {
        let boxes = [
            (37, 23, 11, 7),
            (11, 7, 37, 23),
            (40, 30, 13, 9),
            (16, 16, 5, 3),
            (7, 1, 3, 2),
            (1, 9, 4, 2),
            (24, 18, 24, 18),
        ];

        for &(source_width, source_height, width, height) in &boxes {
            let rgb = image::RgbImage::from_raw(
                source_width,
                source_height,
                samples(source_width, source_height, 3),
            )
            .unwrap();
            let rgb = image::DynamicImage::ImageRgb8(rgb);
            assert_eq!(
                resize_picture_to_bgra(&rgb, width, height),
                the_crates_bgra(&rgb, width, height),
                "Rgb8 {source_width}x{source_height} -> {width}x{height}"
            );

            let rgba = image::RgbaImage::from_raw(
                source_width,
                source_height,
                samples(source_width, source_height, 4),
            )
            .unwrap();
            let rgba = image::DynamicImage::ImageRgba8(rgba);
            assert_eq!(
                resize_picture_to_bgra(&rgba, width, height),
                the_crates_bgra(&rgba, width, height),
                "Rgba8 {source_width}x{source_height} -> {width}x{height}"
            );

            let luma = image::GrayImage::from_raw(
                source_width,
                source_height,
                samples(source_width, source_height, 1),
            )
            .unwrap();
            let luma = image::DynamicImage::ImageLuma8(luma);
            assert_eq!(
                resize_picture_to_bgra(&luma, width, height),
                the_crates_bgra(&luma, width, height),
                "Luma8 {source_width}x{source_height} -> {width}x{height}"
            );

            let luma_alpha = image::GrayAlphaImage::from_raw(
                source_width,
                source_height,
                samples(source_width, source_height, 2),
            )
            .unwrap();
            let luma_alpha = image::DynamicImage::ImageLumaA8(luma_alpha);
            assert_eq!(
                resize_picture_to_bgra(&luma_alpha, width, height),
                the_crates_bgra(&luma_alpha, width, height),
                "LumaA8 {source_width}x{source_height} -> {width}x{height}"
            );
        }
    }

    #[test]
    fn an_rgba_image_and_a_bgra_buffer_resize_to_the_crates_own_bytes() {
        for &(source_width, source_height, width, height) in
            &[(37, 23, 11, 7), (11, 7, 37, 23), (24, 18, 24, 18)]
        {
            let raw = samples(source_width, source_height, 4);
            let rgba =
                image::RgbaImage::from_raw(source_width, source_height, raw.clone()).unwrap();
            let before = image::imageops::resize(
                &rgba,
                width,
                height,
                image::imageops::FilterType::Triangle,
            )
            .into_raw();
            assert_eq!(
                resize_rgba_image(&rgba, width, height).into_raw(),
                before,
                "RgbaImage {source_width}x{source_height} -> {width}x{height}"
            );

            let before = image::imageops::resize(
                &rgba,
                width,
                height,
                image::imageops::FilterType::Triangle,
            )
            .into_raw();
            assert_eq!(
                resize_bgra_pixels(&raw, source_width, source_height, width, height),
                before,
                "BGRA {source_width}x{source_height} -> {width}x{height}"
            );
        }
    }

    /// The crate's own ops reproducing `src/ui/preview_window/load.rs::oriented_image`'s EXIF
    /// turns (`fliph`/`rotate180`/`flipv`/`rotate90` + flip/`rotate270`); parity test compares
    /// against exactly the bytes the old road composed.
    fn the_crates_oriented(image: &image::DynamicImage, orientation: u8) -> image::DynamicImage {
        match orientation {
            2 => image.fliph(),
            3 => image.rotate180(),
            4 => image.flipv(),
            5 => image.rotate90().fliph(),
            6 => image.rotate90(),
            7 => image.rotate90().flipv(),
            8 => image.rotate270(),
            _ => image.clone(),
        }
    }

    #[test]
    fn the_streaming_oriented_resample_is_the_crates_own_bytes_for_all_eight_orientations() {
        let (source_width, source_height) = (13u32, 9u32);
        for orientation in 1..=8u8 {
            let transposed = (5..=8).contains(&orientation);
            let (oriented_width, oriented_height) = if transposed {
                (source_height, source_width)
            } else {
                (source_width, source_height)
            };
            let boxes = [(oriented_width, oriented_height), (5, 7), (17, 11), (1, 3)];
            for &(width, height) in &boxes {
                for channels in [1usize, 2, 3, 4] {
                    let raw = samples(source_width, source_height, channels);
                    let image = match channels {
                        1 => image::DynamicImage::ImageLuma8(
                            image::GrayImage::from_raw(source_width, source_height, raw).unwrap(),
                        ),
                        2 => image::DynamicImage::ImageLumaA8(
                            image::GrayAlphaImage::from_raw(source_width, source_height, raw)
                                .unwrap(),
                        ),
                        3 => image::DynamicImage::ImageRgb8(
                            image::RgbImage::from_raw(source_width, source_height, raw).unwrap(),
                        ),
                        _ => image::DynamicImage::ImageRgba8(
                            image::RgbaImage::from_raw(source_width, source_height, raw).unwrap(),
                        ),
                    };
                    let expected =
                        the_crates_bgra(&the_crates_oriented(&image, orientation), width, height);
                    let got = resize_picture_oriented_to_bgra(&image, orientation, width, height)
                        .expect("an 8-bit picture takes the fused orientation road");
                    assert_eq!(
                        got, expected,
                        "orientation {orientation} channels {channels} {width}x{height}"
                    );
                }
            }
        }
    }

    #[test]
    fn a_sixteen_bit_picture_still_takes_the_crates_road() {
        let source = image::ImageBuffer::<image::Rgb<u16>, Vec<u16>>::from_fn(9, 7, |x, y| {
            image::Rgb([
                (x * 7000 + y * 300) as u16,
                (y * 9000 + x * 100) as u16,
                ((x + y) * 4000) as u16,
            ])
        });
        let image = image::DynamicImage::ImageRgb16(source);
        assert_eq!(
            resize_picture_to_bgra(&image, 5, 4),
            the_crates_bgra(&image, 5, 4)
        );
    }
}
