//! Animated JPEG XL, decoded by `jxl-oxide`; still `.jxl` pictures go through `wic_image`, not
//! this module.
//!
//! `src/formats/head.rs::facts` classifies `.jxl` by signature (`begins_like_jxl`) and by the
//! codestream image header's animation flag (`is_animated`). `Plays(Jxl)` routes to
//! `src/ui/preview_window/animated.rs::load_animated_jxl`, which calls `animation` once for
//! timing/size and then `Animation::keyframe` per keyframe. Still `.jxl` goes through
//! `PictureCodec` -> `src/readers/wic_image.rs` (Windows JPEG XL Image Extension); no Windows
//! codec is involved in the animated path.
//!
//! The animation flag lives in the codestream image header, behind any container boxes, not in a
//! byte pattern; `is_animated` feeds the file's opening (`HEADER_BYTES`) to a fresh `jxl-oxide`
//! decoder. Only `animation` reads the whole file, under `read_within_budget`.
//!
//! GOTCHA: a frame's duration is in ticks, not milliseconds (see `ticks_to_ms`).

use crate::config::config::{decode_budget_bytes, frame_bytes_within_budget, read_within_budget};
use jxl_oxide::{AllocTracker, InitializeResult, JxlImage, NullCms, PixelFormat, Render};
use std::io::Read;
use std::path::Path;

/// Maximum bytes read from a file's opening by `read_head`/`open_header`.
/// UNIT: bytes, 64 KiB. A container may put metadata/boxes before the codestream; a header
/// needing more than this answers `is_animated` false rather than reading the file in full.
const HEADER_BYTES: u64 = 64 * 1024;

/// Bare-codestream magic: 2 bytes `FF 0A` (the JPEG XL codestream/image-header signature).
const CODESTREAM_SIGNATURE: [u8; 2] = [0xff, 0x0a];

/// 12-byte `JXL ` container signature box: big-endian size 12, type `JXL `, payload `0D 0A 87 0A`.
const CONTAINER_SIGNATURE: [u8; 12] = [
    0x00, 0x00, 0x00, 0x0c, b'J', b'X', b'L', 0x20, 0x0d, 0x0a, 0x87, 0x0a,
];

/// True iff the codestream image header carries an animation header (`metadata.animation`).
///
/// Called by `src/formats/head.rs::facts` after `begins_like_jxl`; cheapest real decoder check:
/// feeds up to `HEADER_BYTES` to a fresh decoder without decoding pixels. Missing file, non-JXL
/// bytes, or a header extending past the head all answer `false` (`open_header` -> `None`).
pub(crate) fn is_animated(path: &Path) -> bool {
    open_header(path).is_some_and(|image| image.image_header().metadata.animation.is_some())
}

/// One decoded animated JXL: the single `JxlImage` every keyframe is rendered from, plus timing
/// and canvas size read once in `animation`.
///
/// WHY one decoder: reopening, reading and parsing the codestream per keyframe read the whole file
/// once per frame for a header that repeats; one `JxlImage` parses it once and `keyframe(index)`
/// renders from it (`JxlImage::render_frame`).
/// INVARIANT: `delays_ms.len() == image.num_loaded_keyframes()` (>= 2, checked in `animation`);
/// `width`/`height` are the file's own canvas size, never 0.
pub(crate) struct Animation {
    image: JxlImage,
    delays_ms: Vec<u32>,
    width: u32,
    height: u32,
}

impl Animation {
    /// Number of keyframes in play order (`delays_ms.len()`).
    pub(crate) fn keyframes(&self) -> usize {
        self.delays_ms.len()
    }

    /// Each keyframe's hold in milliseconds, in play order. May be 0 when the file gave no hold;
    /// `src/ui/preview_window/animated.rs::load_animated_jxl` floors it to
    /// `MIN_ANIMATION_FRAME_DELAY_MS`.
    pub(crate) fn delays_ms(&self) -> &[u32] {
        &self.delays_ms
    }

    /// Canvas size every keyframe is decoded at (the file's own).
    pub(crate) fn size(&self) -> (u32, u32) {
        (self.width, self.height)
    }

    /// One keyframe, full canvas, BGRA four bytes per pixel
    /// (see `src/ui/preview_window/pixels.rs::rgba_to_bgra`).
    ///
    /// `index` counts keyframes, not frames: between keyframes a JXL animation may hold frames
    /// (reference-only, LF, zero-duration) that are only blended into the next keyframe. Past the
    /// last keyframe -> `None`.
    pub(crate) fn keyframe(&self, index: usize) -> Option<Vec<u8>> {
        // Hover decode budget checked against the 4-bytes-per-pixel BGRA canvas before rendering.
        frame_bytes_within_budget(self.width, self.height, 4)?;

        compose(&self.image, &self.image.render_frame(index).ok()?)
    }
}

/// Opens `path` once and returns its `Animation` (timing, canvas size, one `JxlImage`), or `None`.
///
/// Reads the whole file via `read_within_budget` and decodes it with `open` (budget-limited
/// `AllocTracker`). `None` when: unreadable/over budget, decode fails, `!image.is_loading_done()`
/// (timing incomplete), no animation header, zero canvas size, or fewer than 2 loaded keyframes
/// (the cue to fall back to the still path).
pub(crate) fn animation(path: &Path) -> Option<Animation> {
    let bytes = read_within_budget(path)?;
    let image = open(&bytes)?;

    // is_loading_done() is false when keyframes or frames are missing; a partially loaded
    // sequence has incomplete timing and is refused rather than played at the wrong speed.
    if !image.is_loading_done() {
        return None;
    }

    let timing = image.image_header().metadata.animation.as_ref()?;
    let (width, height) = size(&image)?;

    let keyframes = image.num_loaded_keyframes();
    if keyframes < 2 {
        return None;
    }

    let mut delays = Vec::with_capacity(keyframes);
    for index in 0..keyframes {
        // Zero-duration non-last frames are not keyframes (jxl-oxide `FrameHeader::is_keyframe`);
        // a 0 hold left here (last frame) passes through unchanged — the caller floors it to
        // `MIN_ANIMATION_FRAME_DELAY_MS`.
        let ticks = image.frame_header(index)?.duration;
        delays.push(ticks_to_ms(
            ticks,
            timing.tps_numerator,
            timing.tps_denominator,
        ));
    }

    Some(Animation {
        image,
        delays_ms: delays,
        width,
        height,
    })
}

/// Converts a frame duration in ticks to the milliseconds the animation engine is given.
///
/// GOTCHA: a duration is in ticks, not milliseconds. The animation header's `tps_numerator /
/// tps_denominator` is ticks per second, so `ms = ticks * denominator * 1000 / numerator`
/// (1000 ticks/s: 100 ticks -> 100 ms; 1 tick/s: 1 tick -> 1000 ms).
///
/// WHY u128: `u32::MAX * u32::MAX * 1000` is ~1000x past u64::MAX and would wrap in release or
/// panic in debug. Result clamps to `u32::MAX`.
/// CONTRACT: numerator == 0 (no timebase), ticks == 0, or denominator == 0 -> 0.
fn ticks_to_ms(ticks: u32, numerator: u32, denominator: u32) -> u32 {
    if numerator == 0 {
        return 0;
    }

    let milliseconds = u128::from(ticks) * u128::from(denominator) * 1000 / u128::from(numerator);

    milliseconds.min(u128::from(u32::MAX)) as u32
}

/// Canvas size from the decoded header; `None` if either dimension is 0 (not previewed).
fn size(image: &JxlImage) -> Option<(u32, u32)> {
    let (width, height) = (image.width(), image.height());

    (width > 0 && height > 0).then_some((width, height))
}

/// Reads up to `HEADER_BYTES` from the opening of `path`; `Some(bytes)` only if the prefix matches
/// `CODESTREAM_SIGNATURE` or `CONTAINER_SIGNATURE`.
///
/// WHY bounded: a non-JXL file reaching `is_animated` costs at most 64 KiB, never a whole read;
/// whole-file reads happen only in `animation` (`read_within_budget`).
fn read_head(path: &Path) -> Option<Vec<u8>> {
    let mut head = Vec::new();
    std::fs::File::open(path)
        .ok()?
        .take(HEADER_BYTES)
        .read_to_end(&mut head)
        .ok()?;

    begins_like_jxl(&head).then_some(head)
}

/// True if `front` starts with either JPEG XL signature: 2-byte bare codestream `FF 0A` or the
/// 12-byte `JXL ` container box.
///
/// Cheap pre-filter called by `src/formats/head.rs::facts` on bytes already in hand, before
/// opening the file: PDF/ZIP/JPEG/executable files must not each cost a 64 KiB read to learn they
/// are not `FF 0A`.
pub(crate) fn begins_like_jxl(front: &[u8]) -> bool {
    front.starts_with(&CODESTREAM_SIGNATURE) || front.starts_with(&CONTAINER_SIGNATURE)
}

/// Parses just the image header from up to `HEADER_BYTES` of the file; `None` if not a JXL,
/// unreadable, malformed, or the header needs bytes past the head.
///
/// Feeds bytes to an uninitialized `JxlImage` until `try_init` yields `Initialized`; used by
/// `is_animated`. Size is not answered here — `animation` gets it from its whole-file decode.
fn open_header(path: &Path) -> Option<JxlImage> {
    let bytes = read_head(path)?;
    let mut uninitialized = JxlImage::builder().build_uninit();
    let mut fed = 0;

    loop {
        let consumed = uninitialized.feed_bytes(&bytes[fed..]).ok()?;
        fed += consumed;

        match uninitialized.try_init().ok()? {
            InitializeResult::Initialized(image) => return Some(image),
            InitializeResult::NeedMoreData(next) => {
                uninitialized = next;

                // consumed == 0 (decoder rejects the bytes) or head exhausted while still
                // needing more: no complete header within HEADER_BYTES.
                if consumed == 0 || fed >= bytes.len() {
                    return None;
                }
            }
        }
    }
}

/// Decodes whole-file `bytes` into a `JxlImage` with `decode_budget_bytes()` as its allocation
/// limit (`AllocTracker::with_limit`), so an oversized claimed shape is refused inside jxl-oxide.
/// Caller already read `bytes` under `read_within_budget`; `None` if the budget does not fit
/// `usize` or the decode fails.
fn open(bytes: &[u8]) -> Option<JxlImage> {
    let budget = usize::try_from(decode_budget_bytes()).ok()?;

    let mut image = JxlImage::builder()
        .alloc_tracker(AllocTracker::with_limit(budget))
        .read(bytes)
        .ok()?;

    // No CMS in the binary: `NullCms` fails any ICC transform request (`CmsNotAvailable`), so a
    // file needing one renders as `None` rather than wrong colours. jxl-oxide's own colour math
    // (XYB, transfer functions, tone mapping) does not use the CMS.
    image.set_cms(NullCms);

    Some(image)
}

/// Composes one rendered keyframe into BGRA (4 bytes/px) or `None` on unsupported format/short
/// stream.
///
/// WHY `Render::stream` over `Render::image_all_channels`: both apply orientation, but `stream`
/// yields only colour + optional black/alpha and folds spot colours into RGB, while
/// `image_all_channels` carries every extra channel (spot colour, depth, extra alpha).
fn compose(image: &JxlImage, render: &Render) -> Option<Vec<u8>> {
    let format = image.pixel_format();

    // Cmyk/Cmyka colour needs an ICC CMS (none in this binary, see `open`): refuse rather than
    // read the black channel as blue.
    if format.has_black() {
        return None;
    }

    let mut stream = render.stream();

    let (width, height, channels) = (stream.width(), stream.height(), stream.channels());
    // Stream's channel count must match what the pixel format promises (e.g. alpha present).
    if width == 0 || height == 0 || channels != format.channels() as u32 {
        return None;
    }

    let count = (width as usize)
        .checked_mul(height as usize)?
        .checked_mul(channels as usize)?;
    let mut samples = vec![0u8; count];

    if stream.write_to_buffer(&mut samples) != count {
        return None;
    }

    let pixel_count = count / channels as usize;
    let mut pixels = Vec::with_capacity(pixel_count.checked_mul(4)?);

    for sample in samples.chunks_exact(channels as usize) {
        let texel = match format {
            PixelFormat::Gray => [sample[0], sample[0], sample[0], 255],
            PixelFormat::Graya => [sample[0], sample[0], sample[0], sample[1]],
            // Rgb/Rgba samples are R,G,B[,A]; app frames are B,G,R,A.
            PixelFormat::Rgb | PixelFormat::Rgba => {
                let alpha = if format.has_alpha() { sample[3] } else { 255 };
                [sample[2], sample[1], sample[0], alpha]
            }
            // Unreachable after the has_black check; kept so the match stays exhaustive without panic!.
            PixelFormat::Cmyk | PixelFormat::Cmyka => return None,
        };

        pixels.extend_from_slice(&texel);
    }

    Some(pixels)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Shared temp folder for this module's tests (`rust-hover-preview-jxl-tests`).
    ///
    /// WHY only negative fixtures: a valid codestream needs a real encoder (`cjxl`); what is
    /// tested here is the contract for non-JXL inputs — answer nothing, never guess, never panic.
    fn folder() -> std::path::PathBuf {
        let folder = std::env::temp_dir().join("rust-hover-preview-jxl-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");

        folder
    }

    #[test]
    fn a_file_that_is_not_a_jxl_is_nothing() {
        let folder = folder();

        let png_named_jxl = folder.join("actually-a-png.jxl");
        std::fs::write(
            &png_named_jxl,
            b"\x89PNG\r\n\x1a\n this is not a JPEG XL at all",
        )
        .expect("a written file");

        // Every byte value once (0..=255): matches neither signature prefix.
        let noise = folder.join("noise.jxl");
        std::fs::write(&noise, (0u8..=255).cycle().take(4096).collect::<Vec<u8>>())
            .expect("a written file");

        for path in [&png_named_jxl, &noise, &folder.join("missing.jxl")] {
            assert!(!is_animated(path), "{path:?}");
            // A non-sequence has no keyframe to answer with either.
            assert!(animation(path).is_none(), "{path:?}");
        }
    }

    #[test]
    fn a_container_that_ends_before_its_codestream_is_nothing() {
        let folder = folder();

        // Container signature + a `jxlc` box declaring 64 bytes of codestream with zero payload:
        // the signature is there, the image header is missing.
        let mut bytes = CONTAINER_SIGNATURE.to_vec();
        bytes.extend_from_slice(&[0x00, 0x00, 0x00, 0x40, b'j', b'x', b'l', b'c']);
        let truncated = folder.join("truncated-container.jxl");
        std::fs::write(&truncated, bytes).expect("a written file");

        assert!(!is_animated(&truncated));
        assert!(animation(&truncated).is_none());
    }

    #[test]
    fn a_codestream_that_stops_after_its_header_plays_nothing() {
        let folder = folder();

        // Bare codestream magic + 24 zero bytes: its header may be invalid or incomplete, so
        // only `is_animated`/`animation` are asserted (never a sequence or a frame).
        let mut bytes = CODESTREAM_SIGNATURE.to_vec();
        bytes.extend_from_slice(&[0u8; 24]);
        let truncated = folder.join("truncated-codestream.jxl");
        std::fs::write(&truncated, bytes).expect("a written file");

        assert!(!is_animated(&truncated));
        assert!(animation(&truncated).is_none());
    }

    /// `ticks_to_ms` at 1000/100/1 ticks per second, zero numerator, and the u32 clamp.
    #[test]
    fn ticks_become_the_milliseconds_they_are() {
        // 1000 ticks/s (the usual timebase): the tick count equals the millisecond count.
        assert_eq!(ticks_to_ms(100, 1000, 1), 100);
        assert_eq!(ticks_to_ms(1, 1000, 1), 1);
        assert_eq!(ticks_to_ms(1500, 1000, 1), 1500);

        // 100 ticks/s: 500 ticks = 5000 ms (`500 * 1 * 1000 / 100`).
        assert_eq!(ticks_to_ms(500, 100, 1), 5000);

        // 1 tick/s: one tick = 1000 ms.
        assert_eq!(ticks_to_ms(1, 1, 1), 1000);

        // numerator == 0 (no timebase): returns 0, never divides by zero.
        assert_eq!(ticks_to_ms(100, 0, 1), 0);

        // u32::MAX ticks at 1 tick/s overflows u32 ms; clamped to u32::MAX.
        assert_eq!(ticks_to_ms(u32::MAX, 1, 1), u32::MAX);
    }
}
