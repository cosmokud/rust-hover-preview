//! Animated HEIF/AVIF containers (`avis` AVIF / `msf1` HEIF sequence brands), decoded through
//! Media Foundation's `IMFSourceReader` decoder rather than its video player.
//!
//! Sequences are ISOBMFF containers; `decode_sequence` reads samples one at a time and returns
//! them as a `Sequence`, which `src/ui/preview_window/animated.rs::load_animated_heif` wraps in
//! `ImageFrame`s with `MediaType::AnimatedHeif` so the drawing code treats it like any other
//! animation. The app's `video_player` playback path is deliberately not used.
//!
//! GOTCHA: Microsoft has never documented that Media Foundation opens either brand as a source,
//! so `None` is the designed answer, not a bug to chase; the caller falls back to the still path
//! (`src/ui/preview_window/load.rs::load_static_image` -> `src/readers/wic_image.rs`), which reads
//! the same file through WIC. `src/formats/codecs.rs::mf_started` starts Media Foundation once per
//! process and also puts the calling thread in a COM apartment, a precondition for every COM call
//! below.

use crate::formats::codecs;
use crate::readers::video_player;
use std::path::Path;
use std::sync::atomic::{AtomicBool, Ordering};
use windows::Win32::Media::MediaFoundation::{
    IMFAttributes, IMFMediaBuffer, IMFMediaType, IMFSample, IMFSourceReader, MFCreateAttributes,
    MFCreateMediaType, MFCreateSourceReaderFromByteStream, MFMediaType_Video, MFVideoFormat_ARGB32,
    MFVideoFormat_RGB32, MF_MT_FRAME_RATE, MF_MT_FRAME_SIZE, MF_MT_MAJOR_TYPE,
    MF_MT_PIXEL_ASPECT_RATIO, MF_MT_SAMPLE_SIZE, MF_MT_SUBTYPE, MF_SOURCE_READERF_ENDOFSTREAM,
    MF_SOURCE_READER_DISCONNECT_MEDIASOURCE_ON_SHUTDOWN, MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING,
    MF_SOURCE_READER_FIRST_VIDEO_STREAM,
};

/// Byte ceiling for the frames of one sequence (sum of `frame.len()`); over it `decode_sequence`
/// returns `None`. UNIT: bytes, 64 MiB.
///
/// WHY: a hover holds its frames while the pointer rests and until the next preview replaces
/// them, so an hours-long sequence decoded whole would be gigabytes of heap. A file over the cap
/// falls back to the still path, the right preview for a file too long to animate.
/// GOTCHA: checked after adding each frame's bytes and before pushing it (`retained >
/// RETAINED_BYTES`), so a returned sequence's total never exceeds the cap; only the failing
/// frame is allocated transiently.
const RETAINED_BYTES: usize = 64 * 1024 * 1024;

/// Frame-count ceiling (2048), independent of frame size.
///
/// WHY: bounds tiny-frame sequences (e.g. 1 px wide) that the byte ceiling would not catch.
/// CONTRACT: reaching it stops decoding and returns the frames read so far (truncated), not `None`.
const MAX_FRAMES: usize = 2048;

// Frame hold bounds, milliseconds.
// MIN: this module's own floor (~30 fps); GIF/APNG use
// `src/ui/preview_window/media_types.rs::MIN_ANIMATION_FRAME_DELAY_MS` (16) and WebP uses
// `webp_playback_fps` (`effective_frame_delay_ms`), never this constant. Zero/absurdly short
// frame times would spin the render loop.
// MAX: clamps broken or slow timestamps; a 2 s slideshow frame is clamped to 1000 ms.
const MIN_FRAME_DELAY_MS: u32 = 33;
const MAX_FRAME_DELAY_MS: u32 = 1000;

/// A sequence decoded whole: canvas size plus per-frame BGRA pixels and hold.
///
/// WHY tuple: the delay sits beside its frame so no index can pair a delay with the wrong
/// picture; `load_animated_heif` makes one `ImageFrame` per entry.
pub(crate) struct Sequence {
    /// Frame size in pixels: what the reader settled on (`negotiated_size`: requested fitted size or
    /// native fallback, read back from the reader).
    pub(crate) width: u32,
    pub(crate) height: u32,
    /// `(bgra_pixels, hold_ms)` in stream order; hold is clamped to
    /// `MIN_FRAME_DELAY_MS..=MAX_FRAME_DELAY_MS`.
    pub(crate) frames: Vec<(Vec<u8>, u32)>,
}

/// Decodes a HEIF/AVIF sequence into `Sequence`, or `None`.
///
/// Size comes from the track's media type inside the decode, so there is no separate measure
/// here: a sequence this engine will not open has no size either, and a still HEIC/AVIF goes
/// through `src/ui/preview_window/load.rs::load_static_image` -> `src/readers/wic_image.rs`, not
/// this module.
///
/// `max_width`/`max_height` are the layout box: `fit_within` asks for a fitted size so the
/// engine scales, and `negotiated_size` falls back to native if the decoder will not scale.
/// `cancel` is checked on entry and between samples, so a hover that moved on stops early.
///
/// CONTRACT: `None` on setup failures (open, missing track, zero box, `!codecs::mf_started()`,
/// failed size negotiation, short sample, `frame_bytes_within_budget`/`RETAINED_BYTES` exceeded)
/// and on fewer than 2 decoded frames — a one-frame file is a still for the still path, which is
/// cheaper and reads more formats. `MAX_FRAMES` truncates rather than returning `None`.
pub(crate) fn decode_sequence(
    path: &Path,
    max_width: u32,
    max_height: u32,
    cancel: &AtomicBool,
) -> Option<Sequence> {
    if max_width == 0 || max_height == 0 || !codecs::mf_started() {
        return None;
    }
    if cancel.load(Ordering::Acquire) {
        return None;
    }

    let byte_stream = video_player::open_stream(path)?;
    let attributes = reader_attributes()?;
    let reader =
        unsafe { MFCreateSourceReaderFromByteStream(&byte_stream, Some(&attributes)) }.ok()?;

    // Native media type: the track's own size, and its frame rate as the timing fallback.
    let native = unsafe { reader.GetNativeMediaType(first_video_stream(), 0) }.ok()?;
    let native_size = frame_size(&native)?;
    let fallback_delay_ms = frame_rate_ms(&native);

    // Fitted request first; `negotiated_size` reports what the reader actually produces.
    let wanted = fit_within(native_size, (max_width, max_height));
    let (width, height, force_opaque) = negotiated_size(&reader, native_size, wanted)?;

    let bytes_per_frame = crate::config::config::frame_bytes_within_budget(width, height, 4)?;
    let mut pixels: Vec<Vec<u8>> = Vec::new();
    let mut times: Vec<i64> = Vec::new();
    let mut durations: Vec<i64> = Vec::new();
    let mut retained = 0usize;

    loop {
        if cancel.load(Ordering::Acquire) {
            return None;
        }

        let mut stream_flags = 0u32;
        let mut timestamp = 0i64;
        let mut sample: Option<IMFSample> = None;

        let read = unsafe {
            reader.ReadSample(
                first_video_stream(),
                0,
                None,
                Some(&mut stream_flags),
                Some(&mut timestamp),
                Some(&mut sample),
            )
        };

        // GOTCHA: end of stream is a success HRESULT with no sample plus the ENDOFSTREAM flag,
        // not an error; read errors are treated as end of stream too.
        if read.is_err() || stream_flags & MF_SOURCE_READERF_ENDOFSTREAM.0 as u32 != 0 {
            break;
        }

        let Some(sample) = sample else {
            break;
        };

        // UNIT: 100-nanosecond presentation ticks. Prefer the sample's own time; the reader's
        // timestamp is the fallback when the sample carries none (or reports 0).
        let time = match unsafe { sample.GetSampleTime() } {
            Ok(sample_time) if sample_time != 0 => sample_time,
            _ => timestamp,
        };
        let duration = unsafe { sample.GetSampleDuration() }.unwrap_or(0);

        let mut frame = sample_pixels(&sample, width, bytes_per_frame)?;

        // `force_opaque` is true only for `RGB32`, whose alpha byte is undefined; `ARGB32` alpha
        // is straight, matching the app's frame format (see `set_output_type`).
        if force_opaque {
            video_player::force_opaque(&mut frame);
        }

        retained = retained.saturating_add(frame.len());
        if retained > RETAINED_BYTES {
            return None;
        }

        pixels.push(frame);
        times.push(time);
        durations.push(duration);

        if pixels.len() >= MAX_FRAMES {
            break;
        }
    }

    // Fewer than two frames is a still (or a file that decoded nothing): let the still path draw it.
    if pixels.len() < 2 {
        return None;
    }

    let delays = frame_delays_ms(&times, &durations, fallback_delay_ms);
    let frames = pixels.into_iter().zip(delays).collect();

    Some(Sequence {
        width,
        height,
        frames,
    })
}

/// Per-frame hold in milliseconds from sample presentation times/durations and a frame-rate
/// fallback.
///
/// UNIT: Media Foundation times are 100-nanosecond ticks; `span / 10_000` is ms (dividing by
/// 1_000 yields microseconds read as ms -> every animation 10x too slow). Presentation times are
/// absolute, so a frame's hold is the gap to the next frame's time, not that time itself.
///
/// Preference: (1) gap to the next presentation time; (2) last frame: its own sample duration
/// (`IMFSample::GetSampleDuration`); (3) gap <= 0 or missing duration: `fallback_ms` (track frame
/// rate) clamped to bounds, else `MIN_FRAME_DELAY_MS`. Result is clamped to
/// `MIN_FRAME_DELAY_MS..=MAX_FRAME_DELAY_MS`.
fn frame_delays_ms(times: &[i64], durations: &[i64], fallback_ms: Option<u32>) -> Vec<u32> {
    let fallback = fallback_ms
        .filter(|ms| *ms > 0)
        .unwrap_or(MIN_FRAME_DELAY_MS)
        .clamp(MIN_FRAME_DELAY_MS, MAX_FRAME_DELAY_MS);

    times
        .iter()
        .enumerate()
        .map(|(index, time)| {
            let span = match times.get(index + 1) {
                Some(next) => next.saturating_sub(*time),
                None => durations.get(index).copied().unwrap_or(0),
            };

            // Negative (out-of-order samples) or zero (repeated timestamp) gap is not a duration:
            // both take the fallback rather than becoming another zero.
            if span <= 0 {
                return fallback;
            }

            // u32::MAX ms ~= 49.7 days; a span that overflows u32 ms is clamped to the ceiling.
            let milliseconds = u32::try_from(span / 10_000).unwrap_or(MAX_FRAME_DELAY_MS);

            milliseconds.clamp(MIN_FRAME_DELAY_MS, MAX_FRAME_DELAY_MS)
        })
        .collect()
}

/// Track frame rate (`MF_MT_FRAME_RATE`) as one frame's hold in ms; `None` if unset/invalid.
/// Fallback for constant-rate sequences whose samples carry no timing of their own.
fn frame_rate_ms(media_type: &IMFMediaType) -> Option<u32> {
    let packed = unsafe { media_type.GetUINT64(&MF_MT_FRAME_RATE) }.ok()?;

    let (numerator, denominator) = video_player::unpack_pair(packed);

    milliseconds_per_frame(numerator, denominator)
}

/// One frame's hold in ms from a rate `numerator / denominator` frames per second:
/// `ms = denominator * 1000 / numerator` (the denominator argument is the dividend).
///
/// A 30/1 rate is 33 ms; 30000/1001 is also 33 ms. `u64` math keeps `denominator * 1000` from
/// overflowing u32. CONTRACT: `None` if either part is 0, if the result exceeds `u32`, or if it
/// truncates to 0 (rates above 1000 fps); callers fall back to `MIN_FRAME_DELAY_MS`.
fn milliseconds_per_frame(numerator: u32, denominator: u32) -> Option<u32> {
    if numerator == 0 || denominator == 0 {
        return None;
    }

    let milliseconds = (u64::from(denominator) * 1_000) / u64::from(numerator);

    u32::try_from(milliseconds).ok().filter(|ms| *ms > 0)
}

/// Frame size from the packed `UINT64` `MF_MT_FRAME_SIZE`: high 32 bits = width, low 32 bits =
/// height (see `src/readers/video_player/frame_copy.rs::unpack_pair`). `None` if either is 0.
fn frame_size(media_type: &IMFMediaType) -> Option<(u32, u32)> {
    let packed = unsafe { media_type.GetUINT64(&MF_MT_FRAME_SIZE) }.ok()?;
    let (width, height) = video_player::unpack_pair(packed);

    (width > 0 && height > 0).then_some((width, height))
}

/// Largest size fitting `bounds` at `size`'s aspect ratio; never scales up (a box larger than
/// the picture returns the picture's own size).
/// UNIT: `u64` intermediates avoid overflow; each returned dimension is >= 1.
fn fit_within(size: (u32, u32), bounds: (u32, u32)) -> (u32, u32) {
    let (source_width, source_height) = (u64::from(size.0), u64::from(size.1));
    let (max_width, max_height) = (u64::from(bounds.0), u64::from(bounds.1));

    let width = source_width.min(max_width);
    let height_at_that_width = (source_height * width / source_width).max(1);

    let (width, height) = if height_at_that_width <= max_height {
        (width, height_at_that_width)
    } else {
        (
            (source_width * max_height / source_height).max(1),
            max_height,
        )
    };

    (
        width.min(u64::from(u32::MAX)) as u32,
        height.min(u64::from(u32::MAX)) as u32,
    )
}

/// Sets the output type (fitted `wanted` first, native second) and reads back what the reader
/// actually produces: `(width, height, force_opaque)`.
///
/// `force_opaque` is true iff the negotiated subtype is `MFVideoFormat_RGB32` (undefined alpha;
/// caller forces it opaque); false for `MFVideoFormat_ARGB32` (straight alpha).
/// GOTCHA: read back via `GetCurrentMediaType` instead of assuming the request took: a video
/// processor may return a different size than requested (cropping, interlacing, macroblock
/// rounding), and copying at the asked shape would produce garbage.
fn negotiated_size(
    reader: &IMFSourceReader,
    native: (u32, u32),
    wanted: (u32, u32),
) -> Option<(u32, u32, bool)> {
    if !set_output_type(reader, wanted) && !set_output_type(reader, native) {
        return None;
    }

    let current = unsafe { reader.GetCurrentMediaType(first_video_stream()) }.ok()?;
    let size = frame_size(&current)?;

    let subtype = unsafe { current.GetGUID(&MF_MT_SUBTYPE) }.ok()?;

    Some((size.0, size.1, subtype == MFVideoFormat_RGB32))
}

/// Tries `MFVideoFormat_ARGB32` then `MFVideoFormat_RGB32` for decoded frames at `size`.
///
/// WHY video processing: `MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING` (set in `reader_attributes`)
/// lets the reader convert decoder output to RGB; without it the reader would ask whether the
/// decoder itself delivers RGB32, which no HEVC/AV1 decoder does, so every sequence would fail.
fn set_output_type(reader: &IMFSourceReader, size: (u32, u32)) -> bool {
    // ARGB32 first: its alpha byte is defined and straight, not premultiplied — `MF_MT_ALPHA_MODE`
    // defaults to `DXGI_ALPHA_MODE_STRAIGHT` when absent, this request sets neither the attribute
    // nor a premultiplying source, and the frame is copied as-is into the app's straight BGRA
    // format (see `src/ui/preview_window/pixels.rs::blend_pixel_over`). RGB32 is the fallback for
    // decoders that only output it; its alpha byte is undefined.
    [MFVideoFormat_ARGB32, MFVideoFormat_RGB32]
        .into_iter()
        .any(|subtype| {
            let Ok(frames) = (unsafe { MFCreateMediaType() }) else {
                return false;
            };

            unsafe { frames.SetGUID(&MF_MT_MAJOR_TYPE, &MFMediaType_Video) }.is_err()
                || unsafe { frames.SetGUID(&MF_MT_SUBTYPE, &subtype) }.is_err()
                || unsafe {
                    frames.SetUINT64(&MF_MT_FRAME_SIZE, (u64::from(size.0) << 32) | u64::from(size.1))
                }
                .is_err()
                || unsafe { frames.SetUINT32(&MF_MT_SAMPLE_SIZE, size.0.saturating_mul(4)) }
                    .is_err()
                // Square pixels (1/1) explicitly: otherwise the processor may carry the
                // container's aspect ratio into frames copied at `size` with no other ratio
                // applied.
                || unsafe {
                    frames.SetUINT64(&MF_MT_PIXEL_ASPECT_RATIO, (1u64 << 32) | 1)
                }
                .is_err()
                || unsafe {
                    reader.SetCurrentMediaType(first_video_stream(), None, &frames)
                }
                .is_err()
        })
}

/// Reader attributes for a hover: video processing on (decoder output -> composable RGB) and
/// source disconnect on shutdown, so dropping the reader releases the byte stream and its file
/// handle instead of holding every hovered sequence open until process exit. `None` on any COM
/// failure.
fn reader_attributes() -> Option<IMFAttributes> {
    let mut attributes: Option<IMFAttributes> = None;
    if unsafe { MFCreateAttributes(&mut attributes, 2) }.is_err() {
        return None;
    }

    let attributes = attributes?;
    if unsafe { attributes.SetUINT32(&MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING, 1) }.is_err() {
        return None;
    }
    if unsafe { attributes.SetUINT32(&MF_SOURCE_READER_DISCONNECT_MEDIASOURCE_ON_SHUTDOWN, 1) }
        .is_err()
    {
        return None;
    }

    Some(attributes)
}

/// Copies one sample's pixels into a tightly packed buffer of `bytes_per_frame` bytes
/// (`width * height * 4`), or `None` if the locked buffer is shorter.
///
/// `ConvertToContiguousBuffer` first: a sample may hold several media buffers, and only the
/// concatenated form is the picture.
/// GOTCHA: stride is assumed to be exactly `width * 4` (rows sliced at `row * row_bytes`); a
/// decoder that pads rows would shear the copy. Any bytes past `bytes_per_frame` are ignored.
/// INVARIANT: `width > 0` (caller gets it from `negotiated_size`/`frame_size`); `row_bytes` is
/// the divisor below and must be non-zero.
/// The buffer is unlocked on every path after a successful lock — a leaked lock starves the
/// reader's buffer pool, so the decoder stops handing out frames after a few hundred.
fn sample_pixels(sample: &IMFSample, width: u32, bytes_per_frame: usize) -> Option<Vec<u8>> {
    let row_bytes = (width as usize).checked_mul(4)?;
    let buffer: IMFMediaBuffer = unsafe { sample.ConvertToContiguousBuffer() }.ok()?;

    let mut data: *mut u8 = std::ptr::null_mut();
    let mut length = 0u32;
    if unsafe { buffer.Lock(&mut data, None, Some(&mut length)) }.is_err() {
        return None;
    }

    let mut pixels = Vec::new();

    // A buffer shorter than the whole picture is a short decode: refuse rather than draw a
    // frame made of whatever follows it.
    if !data.is_null() && (length as usize) >= bytes_per_frame {
        // SAFETY: `data`/`length` come from a successful `Lock` on this live buffer; `data` is
        // non-null and valid for `length` bytes while locked. `buffer.Unlock()` below runs after
        // the last use of `available`.
        let available = unsafe { std::slice::from_raw_parts(data, length as usize) };

        pixels.reserve(bytes_per_frame);
        for row in 0..(bytes_per_frame / row_bytes) {
            let start = row * row_bytes;
            // Defensive get(): unreachable while `length >= bytes_per_frame` and `width > 0`.
            let Some(row_pixels) = available.get(start..start + row_bytes) else {
                break;
            };
            pixels.extend_from_slice(row_pixels);
        }
    }

    unsafe {
        let _ = buffer.Unlock();
    }

    (pixels.len() == bytes_per_frame).then_some(pixels)
}

/// `MF_SOURCE_READER_FIRST_VIDEO_STREAM` (-4 sentinel) as the `u32` the reader APIs expect.
fn first_video_stream() -> u32 {
    MF_SOURCE_READER_FIRST_VIDEO_STREAM.0 as u32
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Shared temp fixture folder for this module's tests.
    fn folder() -> std::path::PathBuf {
        let folder = std::env::temp_dir().join("rust-hover-preview-heif-sequence-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");
        folder
    }

    /// Writes `bytes` to `name` under `folder()` and returns the path.
    fn write(name: &str, bytes: &[u8]) -> std::path::PathBuf {
        let path = folder().join(name);
        std::fs::write(&path, bytes).expect("a written file");
        path
    }

    /// Non-sequences decode to `None`: random bytes and a missing path.
    ///
    /// WHY no real sequence fixture: whether Media Foundation opens a `msf1`/`avis` sequence is a
    /// property of the machine's MF/codec packages, not of this code; a fixture that decodes on one
    /// machine says nothing about another.
    #[test]
    fn a_file_that_is_not_a_sequence_is_answered_with_nothing() {
        let not_a_container = write("not-a-container.avif", &[0x8f; 512]);
        let missing = folder().join("missing.avif");

        let cancel = AtomicBool::new(false);
        // `is_none` rather than equality: `Sequence` has no PartialEq.
        assert!(
            decode_sequence(&missing, 256, 256, &cancel).is_none(),
            "a file that is not there is not a sequence"
        );
        assert!(
            decode_sequence(&not_a_container, 256, 256, &cancel).is_none(),
            "random bytes are not a container"
        );
    }

    /// Containers with a valid-looking header and no usable track answer `None`: an `avif`
    /// `ftyp` box cut short (declares 24 bytes, has 20) and an `mif1` `ftyp` followed by a
    /// header-only `mdat` box.
    #[test]
    fn a_container_that_stops_after_its_header_is_answered_with_nothing() {
        let mut truncated_ftyp = Vec::new();
        truncated_ftyp.extend_from_slice(&[0x00, 0x00, 0x00, 0x18]); // box size
        truncated_ftyp.extend_from_slice(b"ftyp");
        truncated_ftyp.extend_from_slice(b"avif"); // major brand
        truncated_ftyp.extend_from_slice(&[0x00, 0x00, 0x00, 0x00]); // minor version
        truncated_ftyp.extend_from_slice(&[0xff, 0xff, 0xff, 0xff]); // claimed next box size

        let truncated = write("truncated.avif", &truncated_ftyp);

        // Structurally shaped, semantically empty: `mif1` ftyp + an mdat box header with no payload.
        let mut empty_item = Vec::new();
        empty_item.extend_from_slice(&[0x00, 0x00, 0x00, 0x10]); // box size
        empty_item.extend_from_slice(b"ftyp");
        empty_item.extend_from_slice(b"mif1");
        empty_item.extend_from_slice(&[0x00, 0x00, 0x00, 0x00]);
        empty_item.extend_from_slice(&[0x00, 0x00, 0x00, 0x08]); // mdat box size (header only)
        empty_item.extend_from_slice(b"mdat");

        let itemless = write("itemless.heif", &empty_item);

        for path in [truncated, itemless] {
            let cancel = AtomicBool::new(false);
            assert!(decode_sequence(&path, 256, 256, &cancel).is_none());
        }
    }

    /// Zero width or height is refused before the file is opened.
    #[test]
    fn a_box_of_nothing_is_refused() {
        let path = write("refused.avif", &[0u8; 32]);
        let cancel = AtomicBool::new(false);

        assert!(decode_sequence(&path, 0, 256, &cancel).is_none());
        assert!(decode_sequence(&path, 256, 0, &cancel).is_none());
    }

    /// An already-set cancel stops the decode before the file is opened.
    #[test]
    fn a_cancelled_hover_decodes_nothing() {
        let path = write("cancelled.avif", &[0u8; 64]);

        assert!(decode_sequence(&path, 256, 256, &AtomicBool::new(true)).is_none());
    }

    /// Hold is the gap to the next *absolute* presentation time; the last frame uses its own
    /// duration. UNIT: Media Foundation times are 100-nanosecond ticks (1,000,000 ticks = 100 ms).
    #[test]
    fn delays_are_the_gaps_between_presentation_times() {
        // 10 fps as absolute timestamps (0, 1e6, 2e6 ticks); only the last sample has a duration
        // (500,000 ticks = 50 ms).
        let times = [0i64, 1_000_000, 2_000_000];
        let durations = [0i64, 0, 500_000];

        assert_eq!(
            frame_delays_ms(&times, &durations, None),
            vec![100, 100, 50],
            "a hundred-nanosecond span of a million is a hundred milliseconds"
        );
    }

    /// Zero/absent timing falls back to the track frame rate (`Some(40)`), else
    /// `MIN_FRAME_DELAY_MS`; identical timestamps must never yield a zero hold that spins the loop.
    #[test]
    fn timing_that_says_nothing_falls_back_to_the_frame_rate() {
        // Every sample at timestamp 0 with no duration: every span is <= 0 -> fallback.
        let times = [0i64, 0, 0];
        let durations = [0i64, 0, 0];

        assert_eq!(
            frame_delays_ms(&times, &durations, Some(40)),
            vec![40, 40, 40],
            "the track's own rate is the only timing there is"
        );
        assert_eq!(
            frame_delays_ms(&times, &durations, None),
            vec![MIN_FRAME_DELAY_MS; 3],
            "and the floor is what is left"
        );
    }

    /// `milliseconds_per_frame` (called by `frame_rate_ms` after `unpack_pair`) for 30/1,
    /// 30000/1001, and zero parts. Tested directly: building a real `IMFMediaType` would depend
    /// on the machine's codecs.
    #[test]
    fn a_frame_rate_is_read_out_of_the_packed_rational() {
        // Integer fps and film's 30000/1001; the latter catches inverting numerator/denominator.
        assert_eq!(milliseconds_per_frame(30, 1), Some(33));
        assert_eq!(
            milliseconds_per_frame(30_000, 1_001),
            Some(33),
            "1001/30 frames a second is still about thirty-three milliseconds"
        );
        assert_eq!(milliseconds_per_frame(0, 1), None, "no rate at all");
        assert_eq!(milliseconds_per_frame(30, 0), None, "a rate over nothing");
    }
}
