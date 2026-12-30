//! Media-stack I/O and frame pixels: `IMFByteStream` over a file, source-reader probes
//! (`audio_probe`), WIC surface allocation, and opaque BGRA copy/resample from a locked bitmap.
//! XREF: module overview in `src/readers/video_player.rs`.

use crate::formats::codecs;
use crate::readers::audio_track;
use std::os::windows::ffi::OsStrExt;
use std::path::Path;
use windows::core::{Interface, GUID, PCWSTR};
use windows::Win32::Graphics::Imaging::{
    GUID_WICPixelFormat32bppBGRA, IWICBitmap, IWICBitmapLock, WICBitmapCacheOnLoad,
    WICBitmapLockWrite,
};
use windows::Win32::Media::MediaFoundation::{
    IMFAttributes, IMFByteStream, IMFSourceReader, MFAudioFormat_AAC, MFAudioFormat_ADTS,
    MFAudioFormat_ALAC, MFAudioFormat_AMR_NB, MFAudioFormat_AMR_WB, MFAudioFormat_DTS,
    MFAudioFormat_Dolby_AC3, MFAudioFormat_Dolby_DDPlus, MFAudioFormat_FLAC, MFAudioFormat_Float,
    MFAudioFormat_MP3, MFAudioFormat_Opus, MFAudioFormat_PCM, MFAudioFormat_Vorbis,
    MFAudioFormat_WMAudioV8, MFAudioFormat_WMAudioV9, MFAudioFormat_WMAudio_Lossless,
    MFCreateMFByteStreamOnStream, MFCreateMediaType, MFCreateSourceReaderFromByteStream,
    MFMediaType_Audio, MF_BYTESTREAM_ORIGIN_NAME, MF_MT_AUDIO_NUM_CHANNELS,
    MF_MT_AUDIO_SAMPLES_PER_SECOND, MF_MT_AVG_BITRATE, MF_MT_MAJOR_TYPE, MF_MT_SUBTYPE,
    MF_PD_DURATION, MF_SOURCE_READER_FIRST_AUDIO_STREAM, MF_SOURCE_READER_MEDIASOURCE,
};
use windows::Win32::System::Com::{IStream, STGM_READ, STGM_SHARE_DENY_NONE};
use windows::Win32::UI::Shell::SHCreateStreamOnFileEx;

/// Allocate a WIC bitmap for the engine to deliver frames into.
/// CONTRACT: `GUID_WICPixelFormat32bppBGRA` (4 B/px, app frame layout), `WICBitmapCacheOnLoad`;
/// `None` if the WIC factory (`src/readers/wic_image.rs::factory`) or `CreateBitmap` fails.
pub(super) fn surface(width: u32, height: u32) -> Option<IWICBitmap> {
    let factory = crate::readers::wic_image::factory()?;

    unsafe {
        factory
            .CreateBitmap(
                width,
                height,
                &GUID_WICPixelFormat32bppBGRA,
                WICBitmapCacheOnLoad,
            )
            .ok()
    }
}

/// Open `path` as an `IMFByteStream` over the file.
/// XREF: used by `src/readers/video_player/playback.rs`, `src/readers/video_player/session.rs`,
/// and `src/readers/heif_sequence.rs`.
///
/// GOTCHA: `SHCreateStreamOnFileEx` takes the path as-is (verbatim `\\?\` prefix included;
/// long/odd paths open) because it opens a path, not a URL — same pattern as
/// `src/readers/pdf_preview.rs::open_document`.
/// CONTRACT: sets `MF_BYTESTREAM_ORIGIN_NAME` to the wide path (handler selection uses the
/// stream's origin name, which a file stream otherwise lacks); `None` if any step fails.
pub(crate) fn open_stream(path: &Path) -> Option<IMFByteStream> {
    let wide: Vec<u16> = path
        .as_os_str()
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();

    let file: IStream = unsafe {
        SHCreateStreamOnFileEx(
            PCWSTR(wide.as_ptr()),
            STGM_READ.0 | STGM_SHARE_DENY_NONE.0,
            0,
            false,
            None::<&IStream>,
        )
    }
    .ok()?;

    let stream = unsafe { MFCreateMFByteStreamOnStream(&file) }.ok()?;
    let attributes: IMFAttributes = stream.cast().ok()?;
    unsafe { attributes.SetString(&MF_BYTESTREAM_ORIGIN_NAME, PCWSTR(wide.as_ptr())) }.ok()?;

    Some(stream)
}

/// Alpha byte every app-composed frame is written with: 255 (opaque), whatever the codec
/// produced.
/// WHY: all four writers (`force_opaque`, `interpolate_row`, `blend_rows`, `copy_row_opaque`)
/// make one decision: sampler sums carry RGB only; the engine converter gives no reliable alpha
/// (see `force_opaque`); `src/readers/heif_sequence.rs`'s `RGB32` fallback has no defined
/// alpha byte.
const OPAQUE: u8 = 255;

/// Force every pixel's alpha byte to `OPAQUE` (255); only caller is
/// `src/readers/heif_sequence.rs` (copies frames as-is, with no copy pass to fold this into).
///
/// WHY: a picture has no transparency here — alpha 0 composites to a preview that fades out or
/// opens blank. Engine output is not reliably opaque: `RGB32` writes no alpha at all
/// (`src/readers/heif_sequence.rs::set_output_type`), and a measured 1920x800 transfer into
/// `MFVideoFormat_ARGB32` held only 253/254/255 across the frame, first frame of a session all
/// 0 — so ARGB32 is not guaranteed 0xFF either. The video path writes alpha during its copy
/// instead (`copy_locked` / `copy_row_opaque` / resamplers) to avoid a separate ~30 MB pass per
/// frame.
/// CONTRACT: trailing 0..=3 bytes (not a whole pixel) are left untouched.
pub(crate) fn force_opaque(pixels: &mut [u8]) {
    // GOTCHA: `as_chunks_mut::<4>` avoids the per-pixel bounds check `chunks_exact_mut` carries;
    // a sub-pixel tail (<4 bytes) is ignored rather than shortened.
    for pixel in pixels.as_chunks_mut::<4>().0 {
        pixel[3] = OPAQUE;
    }
}

/// Unpack a Media Foundation `UINT64` pair: high 32 bits = first value, low 32 = second.
/// UNIT: `MF_MT_FRAME_SIZE` = width/height; `MF_MT_PIXEL_ASPECT_RATIO` and `MF_MT_FRAME_RATE`
/// = numerator/denominator. XREF: `src/readers/video_player/playback.rs::header`,
/// `src/readers/heif_sequence.rs`.
/// WHY: explicit unpacking mirrors the packing so width/height cannot be swapped (a file that
/// opens and then decodes transposed).
pub(crate) fn unpack_pair(packed: u64) -> (u32, u32) {
    ((packed >> 32) as u32, packed as u32)
}

/// Lock `bitmap` for writing and return `(lock, pixels, stride)`; shared prologue of
/// `copy_locked` and `resample_locked`.
/// CONTRACT: returned slice covers the `size` bytes `GetDataPointer` reports and borrows the
/// lock's data pointer, so the returned lock must outlive it; `None` on lock/stride/pointer
/// failure.
fn locked_surface(bitmap: &IWICBitmap) -> Option<(IWICBitmapLock, &[u8], usize)> {
    let lock = unsafe { bitmap.Lock(std::ptr::null(), WICBitmapLockWrite.0 as u32) }.ok()?;
    let stride = (unsafe { lock.GetStride() }).ok()? as usize;

    let mut size: u32 = 0;
    let mut data: *mut u8 = std::ptr::null_mut();
    if unsafe { lock.GetDataPointer(&mut size, &mut data) }.is_err() || data.is_null() {
        return None;
    }

    // SAFETY: `GetDataPointer` succeeded with non-null `data` valid for `size` bytes; caller
    // keeps the returned lock alive beside the slice.
    Some((
        lock,
        unsafe { std::slice::from_raw_parts(data, size as usize) },
        stride,
    ))
}

/// Resample the locked surface (`picture`, displayed shape) into `pixels` at `box_size`
/// (`box_size.0 * box_size.1` BGRA pixels, alpha opaque) via `scale_rows`; used when this side
/// scales (`scales_here` in `src/readers/video_player/playback.rs`).
///
/// CONTRACT: `pixels` is resized only when its length differs from
/// `box_size.0 * box_size.1 * 4` (never zeroed; every byte is overwritten); `rows` is the
/// two-row cache; `false` on lock failure, size overflow, or short source/out.
/// WHY: reads picture rows from the lock on demand instead of copying the whole engine surface
/// first; `pixels` is reused across frames to avoid per-frame ~30 MB reallocation.
pub(super) fn resample_locked(
    bitmap: &IWICBitmap,
    pixels: &mut Vec<u8>,
    picture: (u32, u32),
    box_size: (u32, u32),
    rows: &mut [Vec<u8>; 2],
) -> bool {
    let Some((_lock, source, stride)) = locked_surface(bitmap) else {
        return false;
    };

    // WHY: `pixels` is reused across frames and fully overwritten below, so resize without
    // zeroing (zeroing a display-sized buffer is ~30 MB per frame at 60 Hz). The buffer may
    // still be sized for an older box (a resized pinned window).
    let row_bytes = box_size.0 as usize * 4;
    let Some(needed) = row_bytes.checked_mul(box_size.1 as usize) else {
        return false;
    };
    if pixels.len() != needed {
        pixels.resize(needed, 0);
    }

    scale_rows(source, stride, picture, box_size, rows, pixels)
}

// Per-thread count of source rows interpolated (`interpolate_row` calls) since the last
// `rows_read_per_destination_row` query.
// WHY: the two-row cache is invisible in output (reading a row twice draws the same frame);
// thread-local because tests run concurrently; `cfg(test)` only.
#[cfg(test)]
thread_local! {
    static ROWS_READ: std::cell::Cell<u64> = const { std::cell::Cell::new(0) };
}

// Average source rows interpolated per destination row for one `scale_rows` run (resets
// `ROWS_READ`, asserts success, returns reads / box height). Test helper: with the row cache
// each source row needed at all is interpolated once, so 2x enlargement reads <= 0.5 per box
// row, 4x <= 0.25, equal size <= 1.0.
#[cfg(test)]
pub(super) fn rows_read_per_destination_row(
    source: &[u8],
    picture: (u32, u32),
    box_size: (u32, u32),
) -> f64 {
    let mut out = vec![0u8; box_size.0 as usize * box_size.1 as usize * 4];
    let mut rows = [Vec::new(), Vec::new()];
    ROWS_READ.with(|read| read.set(0));

    assert!(scale_rows(
        source,
        picture.0 as usize * 4,
        picture,
        box_size,
        &mut rows,
        &mut out
    ));

    ROWS_READ.with(|read| read.replace(0)) as f64 / f64::from(box_size.1)
}

/// 16.16 fixed-point step of exactly one source pixel per destination pixel: `1 << 16`.
/// CONTRACT: `step == A_WHOLE_PIXEL` iff `box_width == picture_width` (integer division makes
/// it exact only at equality); `interpolate_row` then copies via `copy_row_opaque`.
pub(super) const A_WHOLE_PIXEL: u64 = 1 << 16;

/// Scale `source` (picture `picture` dims, `stride` bytes/row) into `out` (`box_size` dims,
/// BGRA, alpha opaque): separable bilinear — `interpolate_row` reads needed picture rows across
/// to box width (256ths weights), `blend_rows` mixes two rows vertically (256ths).
///
/// Same bilinear reading and 256ths weights as `src/ui/preview_window/paint.rs::resample_into_band`,
/// but 16.16 fixed-point mapping here (destination centre mapped back minus half a pixel) vs
/// 32.32 there. Used when this side scales (box larger than picture on either axis, see
/// `src/readers/video_player/playback.rs::scales_here`); the row cache only pays off on
/// enlargement, not shrink.
///
/// ORDER: `rows`/`held` cache the last two interpolated source rows. Upper hit -> reuse its
/// index; miss -> interpolate into `rows[0]`, `held[0] = upper_row`. Lower equal to upper
/// (clamped last picture row) -> reuse `upper`; else cache hit -> reuse; else interpolate into
/// `rows[1 - upper]`. On enlargement the lower row of a row is usually the upper of the next,
/// so each needed source row is interpolated once per run; when rows do not pair (shrink or
/// large step) each destination row reads its own.
///
/// CONTRACT: returns false, leaving `out` untouched, on any zero dim, overflow of
/// `box_width*4*box_height` or `stride*(picture_height-1) + picture_width*4`, or when
/// `source.len()`/`out.len()` are below those sizes.
pub(super) fn scale_rows(
    source: &[u8],
    stride: usize,
    picture: (u32, u32),
    box_size: (u32, u32),
    rows: &mut [Vec<u8>; 2],
    out: &mut [u8],
) -> bool {
    let (picture_width, picture_height) = picture;
    let (box_width, box_height) = box_size;

    if picture_width == 0 || picture_height == 0 || box_width == 0 || box_height == 0 {
        return false;
    }

    let row_bytes = box_width as usize * 4;
    let Some(needed) = row_bytes.checked_mul(box_height as usize) else {
        return false;
    };

    // CONTRACT: every source row this reads must exist; `picture_bytes` is the last row's end
    // (`stride*(h-1) + width*4`). The lock spans the whole surface, so a short source means the
    // engine wrote less than it claimed (half a frame is no frame).
    let Some(picture_bytes) = stride
        .checked_mul(picture_height as usize - 1)
        .and_then(|rows| rows.checked_add(picture_width as usize * 4))
    else {
        return false;
    };
    if source.len() < picture_bytes || out.len() < needed {
        return false;
    }

    // UNIT: 16.16 fixed point; destination pixel centre mapped back: `v*step + step/2 - 0x8000`
    // (saturating at 0). Centre-mapping idea as `resample_into_band` (which uses 32.32).
    let step_x = ((picture_width as u64) << 16) / box_width as u64;
    let step_y = ((picture_height as u64) << 16) / box_height as u64;

    for row in rows.iter_mut() {
        row.resize(row_bytes, 0);
    }

    // Which source row each `rows` buffer holds (`None` = empty), so cached rows are reused.
    let mut held: [Option<u32>; 2] = [None, None];

    for y in 0..box_height as usize {
        let sy = (y as u64 * step_y + step_y / 2).saturating_sub(0x8000);
        let upper_row = (((sy >> 16) as usize).min(picture_height as usize - 1)) as u32;
        let lower_row = (upper_row + 1).min(picture_height - 1);
        let weight = ((sy & 0xFFFF) >> 8) as u32;

        // ORDER: upper lookup checks both cached rows; miss interpolates into `rows[0]` and
        // records `held[0] = upper_row` (overwrites any stale row 0).
        let upper = match held.iter().position(|row| *row == Some(upper_row)) {
            Some(index) => index,
            None => {
                interpolate_row(
                    source,
                    stride,
                    picture_width,
                    upper_row as usize,
                    step_x,
                    &mut rows[0],
                );
                held[0] = Some(upper_row);

                0
            }
        };

        // ORDER: lower row: reuse `upper` when clamped at the last picture row
        // (`lower_row == upper_row`); else check cache; else interpolate into `rows[1 - upper]`.
        // WHY: without caching the lower row, 4x enlargement re-reads each pair for all 16 of
        // its destination rows (a full picture pass wasted).
        let lower = if lower_row == upper_row {
            // GOTCHA: the last picture row is its own lower half (`lower_row == upper_row`);
            // blending it with itself yields the row.
            upper
        } else if let Some(index) = held.iter().position(|row| *row == Some(lower_row)) {
            index
        } else {
            let index = 1 - upper;

            interpolate_row(
                source,
                stride,
                picture_width,
                lower_row as usize,
                step_x,
                &mut rows[index],
            );
            held[index] = Some(lower_row);

            index
        };

        let destination = &mut out[y * row_bytes..(y + 1) * row_bytes];
        blend_rows(&rows[upper], &rows[lower], weight, destination);
    }

    true
}

/// Interpolate one picture row (`picture_row` of `source`, `stride` bytes/row) across to box
/// width (`out`, 4 B/px) with 256ths bilinear weights; alpha is written `OPAQUE`, never read.
///
/// CONTRACT: caller (`scale_rows`) guarantees `picture_width > 0` and the source row in
/// bounds; `out` is `box_width * 4` bytes.
/// GOTCHA: `step == A_WHOLE_PIXEL` (box width == picture width — e.g. an enlargement on one
/// axis only, as a non-square-pixel picture gets) bypasses the loop with `copy_row_opaque`.
/// UNIT: `step` is 16.16; `sx = (x*step + step/2).saturating_sub(0x8000)`.
/// `#[cfg(test)]`: increments `ROWS_READ` once per call.
pub(super) fn interpolate_row(
    source: &[u8],
    stride: usize,
    picture_width: u32,
    picture_row: usize,
    step: u64,
    out: &mut [u8],
) {
    #[cfg(test)]
    ROWS_READ.with(|read| read.set(read.get() + 1));

    let start = picture_row * stride;
    let picture_row = &source[start..start + picture_width as usize * 4];

    if step == A_WHOLE_PIXEL {
        copy_row_opaque(picture_row, out);
        return;
    }

    let last = picture_width as usize - 1;

    for (x, pixel) in out.as_chunks_mut::<4>().0.iter_mut().enumerate() {
        let sx = (x as u64 * step + step / 2).saturating_sub(0x8000);
        let left = ((sx >> 16) as usize).min(last);
        let right = (left + 1).min(last);
        let weight = ((sx & 0xFFFF) >> 8) as u32;

        let (near, far) = (left * 4, right * 4);
        for channel in 0..3 {
            let mixed = picture_row[near + channel] as u32 * (256 - weight)
                + picture_row[far + channel] as u32 * weight;

            pixel[channel] = ((mixed + 128) >> 8) as u8;
        }

        pixel[3] = OPAQUE;
    }
}

/// Vertical bilinear half: blend `upper`/`lower` interpolated BGRA rows (4-byte chunks zipped)
/// by `weight` (0..=255, lower row weight; `near_weight = 256 - weight`), rounding
/// `(sum + 128) >> 8`; output alpha is always `OPAQUE`.
fn blend_rows(upper: &[u8], lower: &[u8], weight: u32, out: &mut [u8]) {
    let near_weight = 256 - weight;

    for ((pixel, upper), lower) in out
        .as_chunks_mut::<4>()
        .0
        .iter_mut()
        .zip(upper.as_chunks::<4>().0)
        .zip(lower.as_chunks::<4>().0)
    {
        for channel in 0..3 {
            let mixed = upper[channel] as u32 * near_weight + lower[channel] as u32 * weight;

            pixel[channel] = ((mixed + 128) >> 8) as u8;
        }

        pixel[3] = OPAQUE;
    }
}

/// Copy a locked engine-scaled bitmap (`width` x `height`) into `pixels` (tightly packed BGRA)
/// in one pass that also forces alpha `OPAQUE`.
///
/// WHY: copy + alpha in one pass — a display-sized frame is ~30 MB; a second alpha walk over a
/// cache-unfriendly buffer cost ~100 MB of traffic per frame on the preview thread.
/// CONTRACT: `pixels` resized to `width*4*height` only if length differs (no zeroing; every byte
/// is overwritten); `false` if `width*4` or `width*4*height` overflows, lock fails, or the
/// locked surface is shorter than `needed`. Rows are read at the lock's `source_stride`.
/// XREF: counterpart of `resample_locked`; called from
/// `src/readers/video_player/session.rs::Session::copy_into` when `scaled == false`.
pub(super) fn copy_locked(
    bitmap: &IWICBitmap,
    pixels: &mut Vec<u8>,
    width: u32,
    height: u32,
) -> bool {
    let Some(stride) = (width as usize).checked_mul(4) else {
        return false;
    };
    let Some(needed) = stride.checked_mul(height as usize) else {
        return false;
    };

    let Some((_lock, source, source_stride)) = locked_surface(bitmap) else {
        return false;
    };
    if source.len() < needed {
        return false;
    }

    // WHY: `pixels` is reused across frames and fully overwritten; resize without zeroing
    // (zeroing a display-sized buffer is ~30 MB per frame at 60 Hz).
    if pixels.len() != needed {
        pixels.resize(needed, 0);
    }

    for row in 0..height as usize {
        let from = row * source_stride;
        let to = row * stride;

        copy_row_opaque(&source[from..from + stride], &mut pixels[to..to + stride]);
    }

    true
}

/// Copy one row of engine pixels (`from`) into one frame row (`to`), writing alpha `OPAQUE`
/// per pixel during the copy (no separate alpha pass).
///
/// Split from `copy_locked` so the alpha path is testable without a bitmap.
/// CONTRACT: 4-byte chunks are zipped; if `to` is longer than `from` (or has a sub-pixel
/// tail), leftover destination bytes are left unchanged — same rule as `force_opaque`.
pub(super) fn copy_row_opaque(from: &[u8], to: &mut [u8]) {
    // WHY: `as_chunks::<4>` yields fixed `[u8; 4]` elements (no per-pixel bounds check) and zip
    // pairs each source pixel with its destination so alpha is written beside its colour bytes.
    for (pixel, from) in to
        .as_chunks_mut::<4>()
        .0
        .iter_mut()
        .zip(from.as_chunks::<4>().0)
    {
        pixel.copy_from_slice(&[from[0], from[1], from[2], OPAQUE]);
    }
}

/// Probe `path` as a sound through Media Foundation; `None` unless this machine can play it.
///
/// CONTRACT: requires `src/formats/codecs.rs::mf_started()`; opens a source reader (header
/// parse only) over `open_stream`, requires a first audio stream, reads subtype/sample
/// rate/channels (converted to `u16`)/average bitrate (values `<= 0` and missing attributes
/// become `None`), then asks the reader to produce *decoded* PCM on stream 0 — succeeds only
/// where a registered decoder can produce PCM (a yes here means "will play"). Duration from
/// `presentation_duration(&reader)` (container's own answer; `None` when absent —
/// `src/ui/preview_window/audio_engine.rs::native_length` falls back to the running engine's
/// `duration()`). `codec` from `codec_name`; `None` is displayed as the file extension by
/// `src/text/audio_preview/card.rs::facts_of`.
/// XREF: `src/readers/audio_track.rs::Track`, `src/readers/audio_track.rs::Player::Native`,
/// `src/readers/audio_seek.rs::planned` (uses the duration for Remember/Middle/Random starts).
pub fn audio_probe(path: &Path) -> Option<audio_track::Track> {
    if !codecs::mf_started() {
        return None;
    }

    let byte_stream = open_stream(path)?;
    let reader =
        unsafe { MFCreateSourceReaderFromByteStream(&byte_stream, None::<&IMFAttributes>) }.ok()?;

    // CONTRACT: no first audio stream (film or other container) -> None.
    let media_type =
        unsafe { reader.GetNativeMediaType(MF_SOURCE_READER_FIRST_AUDIO_STREAM.0 as u32, 0) }
            .ok()?;

    let subtype = unsafe { media_type.GetGUID(&MF_MT_SUBTYPE) }.ok()?;
    let rate = unsafe { media_type.GetUINT32(&MF_MT_AUDIO_SAMPLES_PER_SECOND) }.ok();
    let channels = unsafe { media_type.GetUINT32(&MF_MT_AUDIO_NUM_CHANNELS) }
        .ok()
        .and_then(|channels| u16::try_from(channels).ok());
    let bitrate = unsafe { media_type.GetUINT32(&MF_MT_AVG_BITRATE) }.ok();
    let duration = presentation_duration(&reader);

    // CONTRACT: "can play" = `SetCurrentMediaType(PCM)` succeeds (registered decoder exists);
    // no sample is decoded here.
    let pcm = unsafe { MFCreateMediaType() }.ok()?;
    unsafe { pcm.SetGUID(&MF_MT_MAJOR_TYPE, &MFMediaType_Audio) }.ok()?;
    unsafe { pcm.SetGUID(&MF_MT_SUBTYPE, &MFAudioFormat_PCM) }.ok()?;
    unsafe { reader.SetCurrentMediaType(MF_SOURCE_READER_FIRST_AUDIO_STREAM.0 as u32, None, &pcm) }
        .ok()?;

    Some(audio_track::Track {
        player: audio_track::Player::Native,
        codec: codec_name(&subtype),
        rate: rate.filter(|rate| *rate > 0),
        channels: channels.filter(|channels| *channels > 0),
        bitrate: bitrate.filter(|bitrate| *bitrate > 0),
        duration,
    })
}

/// Container duration of the reader in seconds; `None` when the media source gives no
/// `MF_PD_DURATION`, or it is non-positive/non-finite.
/// UNIT: `MF_PD_DURATION` is 100 ns ticks; divided by `10_000_000.0`.
/// XREF: `src/readers/video_player/playback.rs::header` and `audio_probe`.
pub(crate) fn presentation_duration(reader: &IMFSourceReader) -> Option<f64> {
    let hundred_nanoseconds = unsafe {
        reader.GetPresentationAttribute(MF_SOURCE_READER_MEDIASOURCE.0 as u32, &MF_PD_DURATION)
    }
    .ok()
    .and_then(|value| u64::try_from(&value).ok())?;

    let seconds = hundred_nanoseconds as f64 / 10_000_000.0;

    (seconds.is_finite() && seconds > 0.0).then_some(seconds)
}

/// Friendly audio codec label for a stream subtype GUID (`MP3`, `AAC`, `WMA Lossless`, ...);
/// `None` when this table has no name.
/// XREF: card falls back to the file extension in `src/text/audio_preview/card.rs::facts_of`.
fn codec_name(subtype: &GUID) -> Option<String> {
    const CODECS: &[(GUID, &str)] = &[
        (MFAudioFormat_MP3, "MP3"),
        (MFAudioFormat_AAC, "AAC"),
        (MFAudioFormat_ADTS, "AAC"),
        (MFAudioFormat_FLAC, "FLAC"),
        (MFAudioFormat_ALAC, "ALAC"),
        (MFAudioFormat_WMAudioV8, "WMA"),
        (MFAudioFormat_WMAudioV9, "WMA"),
        (MFAudioFormat_WMAudio_Lossless, "WMA Lossless"),
        (MFAudioFormat_Dolby_AC3, "Dolby Digital"),
        (MFAudioFormat_Dolby_DDPlus, "Dolby Digital Plus"),
        (MFAudioFormat_DTS, "DTS"),
        (MFAudioFormat_AMR_NB, "AMR"),
        (MFAudioFormat_AMR_WB, "AMR-WB"),
        (MFAudioFormat_Opus, "Opus"),
        (MFAudioFormat_Vorbis, "Vorbis"),
        (MFAudioFormat_PCM, "PCM"),
        (MFAudioFormat_Float, "PCM"),
    ];

    CODECS
        .iter()
        .find(|(codec, _)| codec == subtype)
        .map(|(_, name)| (*name).to_string())
}
