//! Turning a decoded picture into the pixels a window is painted with: the header-sniffing
//! decodes, the tone-mapped read of a high-dynamic-range file, and the compose, scale and blend a
//! frame goes through on its way into a band.

use super::*;

/// Decode an image by sniffing its magic bytes rather than by the name it is written under.
///
/// A picture is decoded by its header always: a `.dat` holding a PNG is a picture, and a
/// `.png` holding a container is a container — which is the kind's question, and it has been
/// asked by the time anything here is reached.
pub(super) fn decode_image_with_header_check(path: &PathBuf) -> Option<image::DynamicImage> {
    let mut reader = image::ImageReader::open(path)
        .ok()?
        .with_guessed_format()
        .ok()?;
    reader.limits(image_decode_limits());

    reader.decode().ok()
}

/// Read image dimensions by sniffing magic bytes instead of trusting the extension.
///
/// A format the `image` crate has no reader for at all is a file it cannot answer for
/// rather than a file that is not a picture, so the codec Windows has is asked before
/// the answer is no: what a hover onto a `.heic`, or onto a still `.webp`, is measured
/// from is its own frame; see `wic_image`.
///
/// A camera raw is the one kind where the header is asked last. Its TIFF directory often
/// opens with the thumbnail the camera keeps for a file manager - an `.ERF` names a
/// 160x120 strip in its first directory and the 3040x2024 reading in the second - so a
/// layout placed from the header is a preview the size of a thumbnail while the codec
/// develops the whole frame. What the codec reports is the size the raw is drawn at, and
/// the picture the file keeps of itself is the answer where no codec is installed.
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

/// The size a picture of a format this app's own decoder does not read is measured
/// from: the frame the codec Windows has for it reports, and — where that codec is the
/// WebP one and the machine has none, which is what a Windows 10 machine usually is —
/// libwebp's, which is in the binary; see `wic_image` and `webp_image`. A `.dds` of a
/// format the codec does not read is measured by the decoder this app carries for the
/// rest of that format; see `dds_image`.
pub(super) fn codec_dimensions(path: &Path) -> Option<(u32, u32)> {
    wic_image::dimensions(path)
        .or_else(|| dds_image::dimensions(path))
        .or_else(|| webp_image::dimensions(path))
}

/// The eight-bit picture a picture whose samples are light is shown as.
///
/// `None` is every picture that holds levels already — a PNG, a JPEG, a BMP, and every
/// other format this app's reader decodes — because a level put through a transfer
/// function a second time is a washed-out picture rather than a corrected one.
///
/// What arrives as one of these is an `.exr` and a Radiance `.hdr`, which are the two
/// float kinds the `image` crate has: three channels for a `.hdr` — and for the `.exr`
/// that was written without an alpha — and four for the one that carries it. A
/// single-channel file is the decoder's to widen, and it arrives as one of the two as
/// well. What the curve does with them is `tone_map`'s; what is done here is the shape,
/// and an alpha is not light and is not put through a curve.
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

/// An alpha as a level: brought into the range and scaled, with no curve applied — what
/// the alpha of a float texture gets as well, and for the same reason: coverage is not
/// light, and a picture composited over a backdrop with a curve put on its alpha is a
/// picture that fades differently from every other one beside it.
pub(super) fn tone_mapped_alpha(alpha: f32) -> u8 {
    if !alpha.is_finite() {
        return 0;
    }

    (alpha.clamp(0.0, 1.0) * 255.0 + 0.5) as u8
}

/// Convert RGBA pixels to BGRA for Windows GDI
///
/// Shared with the readers that hand back their own pixels rather than going through the
/// `image` crate — a texture this app decodes itself, a codec's own frame — because a
/// frame is composed in one order whatever produced it (see `dds_image`).
#[cfg_attr(not(test), allow(dead_code))]
pub(crate) fn rgba_to_bgra(rgba: &[u8]) -> Vec<u8> {
    let mut bgra = rgba.to_vec();
    rgba_to_bgra_in_place(&mut bgra);
    bgra
}

/// Swap the red and blue channels of an RGBA buffer in place, for a caller that owns the bytes
/// and has no use for the RGBA copy after it: a 4K frame is one full allocation smaller at its
/// peak than converting into a second buffer beside it.
pub(crate) fn rgba_to_bgra_in_place(pixels: &mut [u8]) {
    for pixel in pixels.as_chunks_mut::<4>().0 {
        pixel.swap(0, 2);
    }
}

pub(super) fn checkerboard_color(x: u32, y: u32) -> (u8, u8, u8) {
    if ((x / 16) + (y / 16)).is_multiple_of(2) {
        (224, 224, 224)
    } else {
        (144, 144, 144)
    }
}

/// Compose `bgra` into `out` (BGRA, top-down) with `background` applied to the
/// alpha channel, for a hover preview: the pixels the picture leaves empty are left empty, since
/// the window is drawn under a pointer that is still working in the listing behind it (see
/// `compose_preview_row`).
///
/// Writes into the caller's buffer so a repaint can target the layered window's
/// DIB directly, and walks it row by row so the per-pixel background position is
/// a row/column counter instead of a division.
///
/// `opaque` is the frame's own answer to whether every one of its pixels has an alpha of 255
/// (see `ImageFrame`). Where it does, the frame *is* the composed surface and the whole of it
/// is one copy: a pixel the backdrop cannot be seen through is the pixel the blend below would
/// have written, in every backdrop kind, because both the premultiply a transparent backdrop
/// asks for and the blend over an opaque one come to the pixel's own bytes where the alpha is
/// 255. That is the difference between a copy and a division per channel per pixel, on every
/// frame of a video or an animation drawn at the size of the display.
///
/// **A picture with transparency in it draws its backdrop, and a see-through one draws the pin**
/// (see `compose_preview_row`): the pixels the picture leaves empty are given the least coverage a
/// pixel can have, so a band this app paints is a band this app's window is hit-tested in, whatever
/// stands behind it — and `fill_band_hit_testable`'s own claim is left to the rows and columns a
/// picture is not drawn in at all (`fill_band_backdrop`).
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

    // A short source used to end up zero padded; keep that.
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

/// The same for a box of a frame rather than the whole of it: the box is where it sits in the
/// frame, which is both what the checkerboard's squares are placed by and what the destination's
/// rows are offset by.
///
/// It is what the corner spinner is composed back through: what is drawn over a frame is drawn
/// into a copy of the corner it sits in rather than into a copy of the frame, and the box is
/// what that copy is (see `render_layered_preview_at`). A box carries what was drawn over the
/// frame, so it is blended however opaque the frame under it was — it is a few thousand pixels
/// either way.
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

/// A box of a frame's pixels, copied out whole: the corner a spinner is drawn into.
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

/// Compose one row of a frame into a row of the window's surface, over `background`.
///
/// `claim_the_empty` is whether the pixels this row's picture leaves with no coverage are this
/// window's to claim — which is not the same question as whether they are the picture's:
/// a *pinned* window is a window whose whole band Windows hit-tests as its own, so a pixel the
/// picture leaves empty is a pixel the press falls through to the listing behind it unless the
/// pin claims the least coverage a pixel can have (see `claim_the_holes`). A hover preview is the
/// opposite arrangement and passes `false`: it stands over a listing the user is working in, and
/// the pixels it leaves empty are the ones a click must reach the file under it through.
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

                // **A pixel the picture leaves empty is the pin's least claim rather than a
                // hole**, which is the one thing a see-through backdrop may not write: a layered
                // window is hit-tested by the shape of its pixels, so a band a picture is drawn
                // over with nothing in it is a band Windows hands to whatever stands behind the
                // pin — a title bar or a seek bar with no pixel under it answers nothing at all,
                // and the hand falls through the very chrome it came for. Made of a pixel with no
                // coverage in it and no other, and the smallest coverage there is: `backdrop
                // * 254/255 + 1` is the backdrop the desktop already shows, a step away from the
                // darkest end of it and never further than that one step (see
                // `fill_band_hit_testable`).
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
        // The background is settled once per row rather than once per pixel: it
        // cannot change inside the loop, and as a per-pixel match it cost a
        // branch on every pixel of every animation frame.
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
                // Squares are placed by where a pixel is in the *frame*, which for a box is
                // not where it is in the box.
                let (r, g, b) = checkerboard_color(x as u32 + x_offset, y);
                blend_pixel_over(px, dst, b as u32, g as u32, r as u32);
            }
        }
    }
}

/// One pixel blended over an opaque background, written opaquely.
#[inline]
pub(super) fn blend_pixel_over(px: &[u8], dst: &mut [u8], bg_b: u32, bg_g: u32, bg_r: u32) {
    let a = px[3] as u32;
    let inv_a = 255 - a;

    dst[0] = ((px[0] as u32 * a + bg_b * inv_a + 127) / 255) as u8;
    dst[1] = ((px[1] as u32 * a + bg_g * inv_a + 127) / 255) as u8;
    dst[2] = ((px[2] as u32 * a + bg_r * inv_a + 127) / 255) as u8;
    dst[3] = 255;
}

/// The scale a preview of `orig` size takes inside a room, for the scale the
/// configuration asked for.
///
/// One function answers it for every use — the size a preview is given, and the
/// room the position modes choose between — so the scale the layout plans and the
/// scale the renderer draws at cannot come apart.
pub(super) fn scale_in_room(
    room_width: f32,
    room_height: f32,
    orig_width: f32,
    orig_height: f32,
    preview_scale: PreviewScale,
) -> f32 {
    let fit_scale = (room_width / orig_width).min(room_height / orig_height);

    // A requested percentage is honored when it fits; anything larger than the
    // available area falls back to the fit scale so nothing is ever clipped. A
    // scale that is a reduction of the fit is a share *of* it, and is applied
    // after it.
    let scale = match preview_scale.target_scale() {
        Some(target_scale) => target_scale.min(fit_scale),
        None => fit_scale,
    };

    scale * preview_scale.fit_share()
}

/// Scale media dimensions to the requested preview scale while never exceeding
/// `max_width`/`max_height`, so the preview always stays fully inside the screen.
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

    // Rounded so a fit scale lands on the exact available size, then clamped so
    // float error can never push the preview past the screen edge.
    let new_width = (orig_width as f32 * scale)
        .round()
        .clamp(1.0, max_width.max(1) as f32) as u32;
    let new_height = (orig_height as f32 * scale)
        .round()
        .clamp(1.0, max_height.max(1) as f32) as u32;

    (new_width, new_height)
}

/// Animation frames stream continuously, so shrinking keeps the cheap nearest
/// filter while enlarging uses a smoother filter to avoid blocky previews.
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

/// Decode a single GIF frame from canvas to an ImageFrame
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

/// The rectangle of the canvas one frame covers, in the canvas's own pixels and clamped to it: a
/// frame that lies partly past the edge paints the part that is on the canvas.
#[derive(Clone, Copy)]
struct GifRect {
    left: usize,
    top: usize,
    width: usize,
    height: usize,
}

/// A GIF's own canvas, which every frame of it is a patch of, and the disposal each frame asks of
/// that canvas once it has been shown.
///
/// **The disposal is what keeps a GIF from trailing.** A frame is a rectangle painted where its
/// own descriptor puts it, and what the canvas does with that rectangle afterwards is the disposal
/// method of the frame's control extension: `Keep` (and `Any`) leaves what it painted, `Background`
/// takes the rectangle back to transparent, and `Previous` puts back what the rectangle held before
/// the frame was painted on it. A canvas that ignored the disposal drew every frame over the last
/// one for ever — a shape that moves leaving a smear of every place it has been, and a frame meant
/// to stand alone standing in front of the one before it.
///
/// It is one canvas for both roads a GIF is read by — the player (`load_animated_gif`) and the
/// pin's own index of the run (`pin_index::walk_animated_gif`) — because a play and a seek that
/// composited the file differently would show two different pictures.
pub(super) struct GifCanvas {
    width: u32,
    height: u32,
    /// The canvas itself: RGBA, four bytes to the pixel, transparent where nothing is painted.
    pixels: Vec<u8>,
    /// What the frame now on the canvas painted over, kept for `DisposalMethod::Previous`: the
    /// rectangle the frame covers, in canvas order, as it was before the frame was painted.
    saved: Vec<u8>,
}

impl GifCanvas {
    /// A canvas of the file's own size, or nothing where that is past the budget a decode may ask
    /// for: the canvas is the one allocation in a GIF's decode that the file itself chooses.
    pub(super) fn new(width: u32, height: u32) -> Option<Self> {
        let bytes = frame_bytes_within_budget(width, height, 4)?;

        Some(Self {
            width,
            height,
            pixels: vec![0u8; bytes],
            saved: Vec::new(),
        })
    }

    /// The canvas as it stands: the picture a frame handed over now is scaled out of.
    pub(super) fn pixels(&self) -> &[u8] {
        &self.pixels
    }

    /// Paint one frame onto the canvas, keeping what the canvas held under it where the frame asks
    /// to have that put back afterwards (see `dispose`).
    pub(super) fn composite(&mut self, frame: &gif::Frame) {
        let rect = self.rect_of(frame);
        if rect.width == 0 || rect.height == 0 {
            return;
        }

        let frame_width = frame.width as usize;
        let frame_height = frame.height as usize;
        // A buffer shorter than the frame's own rectangle is a frame no pixel can be read out of:
        // nothing is painted rather than a picture sheared by however much is missing — and a frame
        // that painted nothing has nothing to put back, so the canvas is taken to transparent rather
        // than to another frame's picture (see `dispose`).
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
                // A pixel with no coverage is not painted: what stands under it is the frame
                // before's, which is the whole of what the transparent index means in a GIF.
                if frame.buffer[src + 3] == 0 {
                    continue;
                }
                let dst = dst_row + column * 4;
                self.pixels[dst..dst + 4].copy_from_slice(&frame.buffer[src..src + 4]);
            }
        }
    }

    /// Do what the frame just handed over asks of the canvas: `Keep` and `Any` leave it as it is,
    /// `Background` takes the frame's rectangle back to transparent, and `Previous` puts back the
    /// canvas the frame was painted over.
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
                        // A canvas begins transparent, so a frame that saved nothing — the first
                        // frame of a file that asks for its rectangle back — is put back to that.
                        Some(saved) => {
                            self.pixels[start..start + row_bytes].copy_from_slice(saved);
                        }
                        None => self.pixels[start..start + row_bytes].fill(0),
                    }
                }
            }
        }
    }

    /// The part of the canvas `frame` covers, clamped to the canvas's own bounds.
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
