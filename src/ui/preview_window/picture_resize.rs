//! Resampling a still picture into its preview box without the float intermediate `image` carries.
//!
//! `image::imageops::resize` builds a `Rgba32FImage` of `source_width × target_height` — sixteen
//! bytes a pixel, so a 24-megapixel photograph scaled to a 2160×1440 preview allocates 131.8 MB of
//! floats to produce an 11.9 MB frame, and a 108-megapixel one 263.7 MB beside its 309 MB decode
//! (see `research-image-ram.md`). What is kept here is the same Triangle filter, the same weights,
//! the same two passes in the same order and the same f32 accumulation and rounding, walked one
//! target row at a time: the vertical pass of a row is held in one `source_width × 4` f32 row
//! buffer (96 KB for a 6000-pixel-wide photograph) and the horizontal pass writes straight into
//! the BGRA frame the preview composes, so the peak is the decoded picture plus the frame itself.
//!
//! The output is the same bytes `image`'s resize followed by `into_rgba8` and the BGRA swap gave
//! (see the parity tests at the bottom). The 8-bit variants take this road; a 16-bit or float
//! picture, which no camera or screenshot preview here reaches in numbers, falls back to `image`.

use super::*;

/// What one destination pixel's channels are written as.
const OUT_BGRA_RGB: u8 = 0;
const OUT_BGRA_RGBA: u8 = 1;
const OUT_BGRA_LUMA: u8 = 2;
const OUT_BGRA_LUMA_ALPHA: u8 = 3;
const OUT_SAME_FOUR: u8 = 4;

/// The source pixels one destination pixel samples, and the normalised weight each takes.
struct Span {
    first: u32,
    weights: Vec<f32>,
}

/// The spans a Triangle scale of `source` pixels to `target` pixels takes, worked out as
/// `image::imageops::sample` works them: ratio and support, the clamped left/right bounds, the
/// kernel at `(i - centre) / sratio`, and one division by the f32 sum in order.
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

#[inline(always)]
fn clamp_round(value: f32) -> u8 {
    value.clamp(0.0, 255.0).round() as u8
}

/// The vertical pass for one destination row, into a four-float buffer one entry per source
/// column: source row `y` weighted by `weight` is added to every column, so each column's
/// channels are accumulated in increasing source-row order, exactly as the crate's own
/// `vertical_sample` accumulates one column at a time.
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

/// One 8-bit picture resampled to `width × height` as `MODE` describes, in the exact arithmetic
/// `image::imageops::resize` uses for `FilterType::Triangle` (see the module header).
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

/// The channels of one destination pixel as `MODE` writes them, from the four f32 channels the
/// two passes accumulated; the mapping every mode applies is the one `image`'s pixels and
/// `into_rgba8` apply to the same channels.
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

/// The horizontal pass of one destination row: the row buffer holds one `(f32 × 4)` value per
/// oriented source column, and `columns` says which of them each destination pixel takes.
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

/// Where an oriented pixel `(xo, yo)` came from in the stored picture of `width × height`:
/// the EXIF orientation's inverse mapping, the one `image`'s `fliph`/`flipv`/`rotate90`/
/// `rotate180`/`rotate270` apply in `oriented_image`.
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

/// One stored row added into the oriented row buffer with `weight`, the stored columns mapped by
/// a horizontal flip where the orientation asks for one. The additions into any one column happen
/// in the caller's increasing source-row order, just as `image`'s `vertical_sample` adds them one
/// column at a time.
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

/// An oriented picture resampled in one streaming pass: the Triangle filter of
/// `resample_triangle`, with the stored picture's pixels read through the orientation's inverse
/// map instead of through a full-size rotated copy. The oriented row is the vertical pass's
/// buffer, so the peak is the stored decode plus the BGRA frame — no rotated native picture.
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
        // The oriented rows are stored columns: the vertical pass walks one stored row per
        // oriented column and adds the span's few adjacent columns in increasing order, so each
        // stored row is read once in cache order and every channel is summed in the crate's own
        // i-increasing order.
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

/// An oriented picture whose box is its own size: every pixel copied through the orientation into
/// the BGRA frame with no float pass at all (the answer `into_rgba8` and the BGRA swap gave the
/// rotated picture). `width` and `height` are the oriented dimensions.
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

/// The BGRA frame an 8-bit picture becomes when resampled to `width × height`, with the same
/// bytes `image::DynamicImage::resize_exact(..., Triangle)` followed by `into_rgba8` and the BGRA
/// swap produce. A variant this does not handle natively takes that road and its temporary.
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

/// The BGRA frame an 8-bit picture becomes when turned the way `orientation` says and resampled
/// to `width × height` in one pass, without the native-size rotated copy `oriented_image` makes.
///
/// `None` is a picture variant this does not handle natively (a 16-bit or float picture), which the
/// caller turns and resamples the old way; an orientation outside the EXIF table is the identity.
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

/// An RGBA picture resampled to `width × height` with the same Triangle filter and arithmetic
/// `image::imageops::resize` gives, without its float intermediate; a copy where the sizes match,
/// which is what the crate's own resize answers for the same box.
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

/// A BGRA buffer resampled to `width × height`, its channel order untouched: the same linear
/// combination gives the same bytes on a swapped order, so a taskbar picture is resized without
/// being copied into an `RgbaImage` first (see `pin_taskbar_mirror`).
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

    /// A deterministic spread of 8-bit samples: every value and every channel order pattern
    /// appears, so a weighting or a rounding difference cannot hide in a flat patch.
    fn samples(width: u32, height: u32, channels: usize) -> Vec<u8> {
        let mut state = 0x1234_5678u32;
        (0..width as usize * height as usize * channels)
            .map(|_| {
                state = state.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
                (state >> 24) as u8
            })
            .collect()
    }

    /// The bytes `image::DynamicImage::resize_exact` then `into_rgba8` and the BGRA swap gave,
    /// which is what the app composed before this module existed.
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

    /// The picture `oriented_image` would have turned, turned by the crate's own operations so the
    /// parity test compares against exactly the bytes the old road composed.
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
