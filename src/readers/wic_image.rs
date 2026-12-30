//! WIC-backed picture reader for formats the `image` crate does not decode: HEIF (`.heic`,
//! `.heif`, `.heics`, `.heifs`, `.hif`), AVIF (`.avif`, `.avifs`, `.avcs`), AVC still
//! (`.avci`), JPEG XL (`.jxl`), JPEG XR (`.jxr`, `.wdp`), still WebP (`.webp`), DDS (`.dds`),
//! camera raws (`.dng`, `.nef`, `.cr3`, ...) and bitmap/icon/cursor resources (`.dib`,
//! `.rle`, `.ico`, `.icon`, `.exif`, `.cur`).
//!
//! XREF: `CODEC_EXTENSIONS` is the exact name set this module claims; every entry is also in
//! `src/formats/lists/built_ins.rs::DEFAULT_IMAGE_EXTENSIONS` (re-exported as
//! `crate::formats::lists::DEFAULT_IMAGE_EXTENSIONS`). `.bmp` is not here: `image` decodes it.
//! Routing: `src/formats/native_formats.rs::picture_job` picks `NativeJob::PictureCodec` for
//! `is_codec_file(path)` unless `src/formats/head.rs::picture_nature` says the file plays
//! (then `Animated*`). Loader: `src/ui/preview_window/load.rs::picture_from_codec` calls
//! `decode`, then falls back to `src/readers/dds_image.rs::decode` and
//! `src/readers/webp_image.rs::decode`; sizing is
//! `src/ui/preview_window/pixels.rs::codec_dimensions`.
//!
//! CONTRACT: decode uses WIC (`CLSID_WICImagingFactory2`) through whatever codec package the
//! machine has; nothing is bundled or installed by the app (Store extensions named in the
//! README: HEIF Image Extension + HEVC/AV1 for `.heic`/`.avif`, JPEG XL Image Extension or
//! the Windows 11 24H2 JXL feature, WebP Image Extension, Raw Image Extension; the app opens
//! a Store page only when the user picks a `Components` row). Missing codec, unopenable file,
//! failed frame decode and over-budget frame all return `None` (no preview). Non-test code
//! never panics; `decode` checks `frame_bytes_within_budget` on the file's own frame before
//! `scaled_pixels` allocates this side's buffer.
//!
//! WHY WIC instead of bundled decoders: patent-encumbered formats, codec binaries larger than
//! this app, hardware acceleration where present, and decode at the requested box.
//!
//! WebP: a still `.webp` is asked of WIC first, then `src/readers/webp_image.rs` (bundled
//! libwebp) when WIC has no WebP codec. Animated WebP never reaches here: `picture_nature`
//! routes `Plays(Webp)` to `src/ui/preview_window/animated.rs::load_animated_webp`. Animated
//! HEIF/JXL try their own readers first and fall through to `load_static_image` on `None`
//! (`src/readers/heif_sequence.rs`, `src/readers/jxl_image.rs`); a still `.jxl` does go
//! through WIC. Camera raws also have `src/readers/raw_preview.rs` (embedded preview) and
//! ImageMagick (`src/formats/magick_formats.rs::is_engine_picture`) as fallbacks.
//!
//! ORIENTATION: this module never applies EXIF orientation (`CopyPixels` asks for
//! `WICBitmapTransformRotate0`). The caller decodes at the stored box and rotates the BGRA
//! frame afterwards: `src/ui/preview_window/load.rs::picture_from_codec` asks with
//! `src/formats/metadata.rs::oriented_size` and calls `src/formats/metadata.rs::orient_bgra`.
//!
//! DDS: `src/readers/dds_image.rs` carries this app's fallback decoder. WIC is still asked
//! first and decodes BC1-BC3 at the preview box (`decode`); on `None`,
//! `src/readers/dds_image.rs::decode` handles uncompressed/masked layouts, BC4-BC7 and DXGI
//! formats, reading only the header and one mip level (`dds_image::preview_level`), not the
//! whole texture.

use crate::config::config::frame_bytes_within_budget;
use std::cell::RefCell;
use std::os::windows::ffi::OsStrExt;
use std::path::Path;
use windows::core::{Interface, PCWSTR};
use windows::Win32::Foundation::GENERIC_READ;
use windows::Win32::Graphics::Imaging::{
    CLSID_WICImagingFactory2, GUID_ContainerFormatIco, GUID_WICPixelFormat32bppBGRA, IWICBitmap,
    IWICBitmapDecoder, IWICBitmapFrameDecode, IWICBitmapScaler, IWICBitmapSource,
    IWICBitmapSourceTransform, IWICColorContext, IWICFormatConverter, IWICImagingFactory,
    WICBitmapDitherTypeNone, WICBitmapInterpolationModeHighQualityCubic,
    WICBitmapPaletteTypeCustom, WICBitmapTransformRotate0, WICDecodeMetadataCacheOnDemand,
};
use windows::Win32::System::Com::{
    CoCreateInstance, CoInitializeEx, CLSCTX_INPROC_SERVER, COINIT_MULTITHREADED,
};
use windows::Win32::UI::Shell::SHCreateMemStream;

/// Extension names routed to WIC (`is_codec_file`) and `CODEC_EXTENSIONS` membership.
///
/// CONTRACT: entries are lowercase ASCII; every one is also in
/// `src/formats/lists/built_ins.rs::DEFAULT_IMAGE_EXTENSIONS`. Formats the `image` crate
/// decodes by name (PNG, JPEG, BMP, TIFF, TGA, QOI, EXR, GIF, PNM, HDR, Farbfeld; see
/// `image` features in Cargo.toml) are NOT here, so
/// `src/ui/preview_window/load.rs::picture_from_codec` never sends them to WIC.
///
/// GOTCHA: `.dib` has no `BITMAPFILEHEADER` to sniff (handled in `open_frame`); `.cur` is a
/// cursor, not the `.ico` `image` opens; `.ico`/`.dds`/`.webp` are here so WIC is asked first
/// (`dds_image`/`webp_image` are fallbacks). `ari` and `mdc` are raw extensions in
/// `src/formats/codecs.rs::RAW_EXTENSIONS` but not here, so they never reach WIC.
const CODEC_EXTENSIONS: &[&str] = &[
    "3fr", "arq", "arw", "avcs", "avif", "avifs", "avci", "cr2", "cr3", "crw", "cur", "dcr", "dds",
    "dib", "dng", "erf", "exif", "fff", "heic", "heics", "heif", "heifs", "hif", "ico", "icon",
    "iiq", "jxl", "jxr", "k25", "kdc", "mef", "mos", "mrw", "nef", "nrw", "orf", "pef", "raf",
    "raw", "rle", "rw2", "rwl", "sr2", "srf", "srw", "wdp", "webp", "x3f",
];

thread_local! {
    /// Per-thread WIC factory cache.
    ///
    /// INVARIANT: WIC objects are apartment-bound, so the factory is created on the thread
    /// that uses it (`factory()`) and never shared across threads. Cleared by
    /// `release_factory` when nothing is on screen, recreated on next use. Holds no decode
    /// state: decoders and frames are created and dropped per decode.
    static FACTORY: RefCell<Option<IWICImagingFactory>> = const { RefCell::new(None) };
}

/// Join this thread's COM apartment (requests MTA) before any WIC call.
///
/// CONTRACT: `CoInitializeEx(None, COINIT_MULTITHREADED)` result is discarded. A thread already
/// in an STA (the tray main thread, initialized `COINIT_APARTMENTTHREADED` in `src/main.rs`, or
/// the viewer main thread) gets `RPC_E_CHANGED_MODE`; the factory is still created in that STA
/// and its objects belong to it. Treating the refusal as failure makes `factory()` return
/// `None`, which `src/formats/codecs.rs::any_image_component` reports as no decoder installed,
/// marking every picture-codec `Components` row missing on machines that decode them fine.
///
/// GOTCHA: unguarded — unlike `src/formats/codecs.rs::initialize_apartment` (per-thread `DONE`
/// latch), each call on a thread already in an MTA increments COM's per-thread init count
/// (`release_factory` -> next `factory()` calls it again); never balanced by `CoUninitialize`,
/// harmless for process lifetime. The preview thread calls it once at the top of
/// `src/ui/preview_window/event_loop.rs::run_preview_window` beside
/// `src/readers/pdf_preview.rs::initialize_apartment`.
pub fn initialize_apartment() {
    unsafe {
        let _ = CoInitializeEx(None, COINIT_MULTITHREADED);
    }
}

/// Whether `path`'s extension (ASCII case-insensitive) is in `CODEC_EXTENSIONS`; name-only,
/// never content.
pub fn is_codec_file(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| extension.to_ascii_lowercase())
        .is_some_and(|extension| CODEC_EXTENSIONS.contains(&extension.as_str()))
}

/// The frame's own stored size `(width, height)` in pixels (`IWICBitmapFrameDecode::GetSize`),
/// not the layout box.
///
/// CONTRACT: for `.ico`/`.cur` the largest entry is measured (`its_largest_frame`). `None`
/// when no installed WIC decoder claims the file, it is not a decodable picture, or its frame
/// measures zero in either dimension.
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    let frame = open_frame(path)?;
    frame_size(&frame)
}

/// Decode `path` to exactly `width`×`height` BGRA, top-down, 4 bytes/pixel.
///
/// CONTRACT: `width == 0 || height == 0` -> `None`; the frame's own `(source_width,
/// source_height)` must pass `frame_bytes_within_budget(..., 4)`
/// (`src/config/config/defaults.rs`, live `decode_budget_bytes()`); `width`/`height` are the
/// stored-orientation box (the caller swaps and rotates afterwards, see module doc). Returns
/// exactly `width * height * 4` bytes or `None` on open/measure/budget/scale failure.
pub fn decode(path: &Path, width: u32, height: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 {
        return None;
    }

    let frame = open_frame(path)?;
    let (source_width, source_height) = frame_size(&frame)?;

    // Budget check on the file's frame (4 B/px), before `scaled_pixels` allocates: asked of
    // the file's shape, not the preview's (the layout chooses that one).
    frame_bytes_within_budget(source_width, source_height, 4)?;

    scaled_pixels(&frame, width, height)
}

/// Convert a BGRA frame from an embedded ICC profile to sRGB via WIC colour management.
///
/// CONTRACT: `pixels` must be exactly `width * height * 4` bytes of BGRA (else `None`).
/// Returns `None` for zero dimension, empty profile, factory/WIC failure (no colour
/// management), a profile WIC rejects, or an identity transform (`transforms_identically` ==
/// `Some(true)`, e.g. an sRGB profile). Callers keep their original pixels on `None`
/// (`src/ui/preview_window/load.rs::load_static_image` and
/// `src/ui/preview_window/load.rs::load_raw_preview`); only a real change returns
/// `Some(converted)` of the same length.
pub(crate) fn to_srgb(pixels: &[u8], width: u32, height: u32, profile: &[u8]) -> Option<Vec<u8>> {
    if width == 0 || height == 0 || profile.is_empty() {
        return None;
    }
    let stride = width.checked_mul(4)?;
    if pixels.len() != stride as usize * height as usize {
        return None;
    }

    let factory = factory()?;

    unsafe {
        let source = factory.CreateColorContext().ok()?;
        source.InitializeFromMemory(profile).ok()?;
        let destination = factory.CreateColorContext().ok()?;
        // EXIF ColorSpace tag value 1 = sRGB (the destination context this call names).
        destination.InitializeFromExifColorSpace(1).ok()?;

        // WHY: most photos/screenshots carry an sRGB profile; WIC converting sRGB to sRGB makes
        // a full-frame bitmap, a full-frame converted buffer and the converter's own copy of
        // the source (~3x the frame; measured ~275 MB private for a 91.6 MB 24 MP frame). The
        // colour transform is per-colour, so a 32-level-per-channel RGB lattice through the
        // same transformer detects identity: `Some(true)` keeps the pixels already decoded.
        if Some(true) == transforms_identically(&factory, &source, &destination) {
            return None;
        }

        let bitmap = factory
            .CreateBitmapFromMemory(width, height, &GUID_WICPixelFormat32bppBGRA, stride, pixels)
            .ok()?;
        let transform = factory.CreateColorTransformer().ok()?;
        transform
            .Initialize(
                &bitmap,
                &source,
                &destination,
                &GUID_WICPixelFormat32bppBGRA,
            )
            .ok()?;

        let mut converted = vec![0u8; pixels.len()];
        transform
            .CopyPixels(std::ptr::null(), stride, &mut converted)
            .ok()?;
        Some(converted)
    }
}

/// Whether `source` -> `destination` leaves a 32×32×32 BGRA lattice (32 levels per channel,
/// 32,768 pixels in a 1024×32 bitmap) bit-for-bit unchanged.
///
/// CONTRACT: `Some(true)` = identity; `Some(false)` = at least one colour changed; `None` =
/// the engine would not create the bitmap/transformer or run `CopyPixels` — callers must take
/// the full conversion path, not assume identity. Alpha is fixed at 255 and compared too.
///
/// # Safety
///
/// `factory`, `source` and `destination` must belong to the calling thread's COM apartment
/// (WIC objects are apartment-bound); callers get them from `factory()` on the same thread.
unsafe fn transforms_identically(
    factory: &IWICImagingFactory,
    source: &IWICColorContext,
    destination: &IWICColorContext,
) -> Option<bool> {
    const STEPS: u32 = 32;
    const WIDTH: u32 = 1024;
    const HEIGHT: u32 = 32;
    const STRIDE: u32 = WIDTH * 4;

    let mut colours = Vec::with_capacity((WIDTH * HEIGHT * 4) as usize);
    for r in 0..STEPS {
        for g in 0..STEPS {
            for b in 0..STEPS {
                let level = |step: u32| (step * 255 / (STEPS - 1)) as u8;
                colours.extend_from_slice(&[level(b), level(g), level(r), 255]);
            }
        }
    }
    debug_assert_eq!(colours.len(), (WIDTH * HEIGHT * 4) as usize);

    unsafe {
        let bitmap = factory
            .CreateBitmapFromMemory(
                WIDTH,
                HEIGHT,
                &GUID_WICPixelFormat32bppBGRA,
                STRIDE,
                &colours,
            )
            .ok()?;
        let transform = factory.CreateColorTransformer().ok()?;
        transform
            .Initialize(&bitmap, source, destination, &GUID_WICPixelFormat32bppBGRA)
            .ok()?;

        let mut converted = vec![0u8; colours.len()];
        transform
            .CopyPixels(std::ptr::null(), STRIDE, &mut converted)
            .ok()?;
        Some(converted == colours)
    }
}

/// The WIC imaging factory for this thread, created on first use and cached in `FACTORY`.
///
/// Shared with `src/formats/codecs.rs::any_image_component` (codec probes) and
/// `src/readers/video_player/frame_copy.rs::surface` (video frames drawn into WIC bitmaps).
/// Calls `initialize_apartment` before `CoCreateInstance`, so a fresh thread with no apartment
/// (e.g. `src/ui/preview_window/hover_facts.rs::spawn_measure_probe`) still gets a factory;
/// `None` when COM creation fails.
pub(crate) fn factory() -> Option<IWICImagingFactory> {
    FACTORY.with(|slot| {
        let mut slot = slot.borrow_mut();

        if slot.is_none() {
            // WIC factory is apartment-bound: a thread with no COM apartment makes
            // `CoCreateInstance` fail (CO_E_NOTINITIALIZED). `initialize_apartment` joins
            // MTA, or keeps the thread's existing STA (`RPC_E_CHANGED_MODE` discarded).
            initialize_apartment();
            *slot = unsafe {
                CoCreateInstance(&CLSID_WICImagingFactory2, None, CLSCTX_INPROC_SERVER).ok()
            };
        }

        slot.clone()
    })
}

/// Drop this thread's cached factory (called by `src/ui/preview_window.rs::clear_idle_caches`
/// when nothing is on screen); the next `factory()` recreates it on the thread that asks.
///
/// GOTCHA: `try_borrow_mut` — a reentrant call while this thread holds the borrow leaves the
/// factory cached instead of panicking. Does not call `CoUninitialize`.
pub(crate) fn release_factory() {
    FACTORY.with(|slot| {
        if let Ok(mut slot) = slot.try_borrow_mut() {
            *slot = None;
        }
    });
}

/// Open `path` through the WIC decoder that claims its header and return the frame
/// `its_largest_frame` selects.
///
/// Decoder selection is content-driven (WIC sniffs the container), not name-driven: a
/// mislabeled file is read by the codec that knows its bytes; a file no installed codec claims
/// (missing extension package) or one that fails to open returns `None`.
///
/// Non-`.dib` paths are passed to `CreateDecoderFromFilename` verbatim (`\\?\` long form
/// included); WIC opens them with the file API, not a broker — asserted by
/// `tests::decodes_a_heic_written_by_the_windows_codec`.
///
/// GOTCHA: `.dib` has no 14-byte `BITMAPFILEHEADER`, which WIC's BMP decoder requires;
/// `is_bitmap_resource` routes it to `bitmap_resource_bytes`, whose bytes are handed over via
/// `SHCreateMemStream` (`CreateDecoderFromStream`) instead.
fn open_frame(path: &Path) -> Option<IWICBitmapFrameDecode> {
    let factory = factory()?;

    if is_bitmap_resource(path) {
        let stream = unsafe { SHCreateMemStream(Some(&bitmap_resource_bytes(path)?)) }?;

        return unsafe {
            let decoder = factory
                .CreateDecoderFromStream(&stream, std::ptr::null(), WICDecodeMetadataCacheOnDemand)
                .ok()?;

            its_largest_frame(&decoder)
        };
    }

    let wide: Vec<u16> = path
        .as_os_str()
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();

    unsafe {
        let decoder = factory
            .CreateDecoderFromFilename(
                PCWSTR(wide.as_ptr()),
                None,
                GENERIC_READ,
                WICDecodeMetadataCacheOnDemand,
            )
            .ok()?;

        its_largest_frame(&decoder)
    }
}

/// Pick the frame a file is shown as: the largest entry for an ICO/CUR collection, frame 0 for
/// every other container.
///
/// CONTRACT: `.ico` and `.cur` share `GUID_ContainerFormatIco`; their frames are separate size
/// entries in file order (not size-sorted — a smallest-first file has the 16-pixel entry at
/// frame 0). Picks the readable frame with the greatest `width * height`; ties keep the
/// earlier frame; frame 0 is the fallback if its own size cannot be read. Callers measure and
/// decode the same chosen entry.
///
/// Other containers (still WebP/GIF etc.) use frame 0: the first frame is the still one.
fn its_largest_frame(decoder: &IWICBitmapDecoder) -> Option<IWICBitmapFrameDecode> {
    let first = unsafe { decoder.GetFrame(0) }.ok()?;

    let collection = unsafe { decoder.GetContainerFormat() }
        .is_ok_and(|format| format == GUID_ContainerFormatIco);
    if !collection {
        return Some(first);
    }

    let count = unsafe { decoder.GetFrameCount() }.unwrap_or(1);
    let mut largest = first;
    let mut largest_area =
        frame_size(&largest).map_or(0, |(width, height)| width.saturating_mul(height));

    // Unreadable entries are skipped; the largest readable entry answers (frame 0 stays the
    // fallback if nothing later is larger).
    for index in 1..count {
        let Ok(frame) = (unsafe { decoder.GetFrame(index) }) else {
            continue;
        };
        let Some((width, height)) = frame_size(&frame) else {
            continue;
        };

        let area = width.saturating_mul(height);
        if area > largest_area {
            largest = frame;
            largest_area = area;
        }
    }

    Some(largest)
}

/// Whether `path` is a `.dib` (ASCII case-insensitive extension) — the one name `open_frame`
/// rewrites through `bitmap_resource_bytes`.
fn is_bitmap_resource(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("dib"))
}

/// Prepend a 14-byte `BITMAPFILEHEADER` to a `.dib` so WIC's BMP decoder accepts it.
///
/// UNIT: bytes, little-endian. File header fields: `BM`, file size (`14 + dib.len()`), 4
/// reserved zeros, and `bfOffBits` = `14 + biSize + bitfield masks + palette_bytes` (the field
/// WIC needs). `biSize` is the DIB header's own u32 at offset 0; masks apply only after a
/// 40-byte header with compression 3/6; `palette_bytes` = 4 * palette entries when
/// `biBitCount <= 8` (`biClrUsed` at offset 32, or `1 << biBitCount` when 0).
///
/// CONTRACT: all offsets/sizes use checked arithmetic and `u32::try_from`; overflow, short
/// header or over-budget file -> `None`.
///
/// WHY whole-file read: a `.dib` on hover is small (`bitmap_resource_bytes_within` bounds the
/// peak at `2 * len + 14` bytes); a stream the codec reads in place is the next step for large
/// `.dib`s.
fn bitmap_resource_bytes(path: &Path) -> Option<Vec<u8>> {
    bitmap_resource_bytes_within(path, crate::config::config::decode_budget_bytes())
}

/// Budgeted `.dib` -> BMP read.
///
/// CONTRACT: peak memory = raw `dib` (`len`) + output `file` (`len + 14`) = `2 * len + 14`
/// bytes, so `max_dib = (budget - 14) / 2` (integer division; odd remainder unused);
/// `budget < 14` -> `None`. `src/engines/supervisor.rs::read_file_within_budget` rejects a
/// metadata size > `max_dib` and a file that grows past it; nothing is allocated first. Exact
/// bound asserted by `tests::dib_resource_rejects_budget_exceeded_and_header_overflow`.
fn bitmap_resource_bytes_within(path: &Path, budget: u64) -> Option<Vec<u8>> {
    let max_dib = budget.checked_sub(14)? / 2;
    let dib = crate::engines::supervisor::read_file_within_budget(path, max_dib)?;
    build_bmp_from_dib(&dib)
}

/// Build a minimal BMP file from a `.dib` body; `None` on short header or arithmetic overflow.
///
/// UNIT: DIB header offsets, little-endian: 0..4 `biSize`, 14..16 `biBitCount`, 16..20
/// `biCompression`, 32..36 `biClrUsed`.
fn build_bmp_from_dib(dib: &[u8]) -> Option<Vec<u8>> {
    let header = u32::from_le_bytes(dib.get(0..4)?.try_into().ok()?) as usize;
    let bits = u16::from_le_bytes(dib.get(14..16)?.try_into().ok()?);
    let compression = u32::from_le_bytes(dib.get(16..20)?.try_into().ok()?);
    let colours = u32::from_le_bytes(dib.get(32..36)?.try_into().ok()?);

    // BI_BITFIELDS (3) after a 40-byte header adds 3 DWORD masks (12 bytes);
    // BI_ALPHABITFIELDS (6) adds 4 (16 bytes). Longer V4/V5 headers carry masks inside.
    let masks: usize = match compression {
        3 | 6 if header == 40 => {
            if compression == 3 {
                12
            } else {
                16
            }
        }
        _ => 0,
    };
    let palette = if bits <= 8 && bits > 0 {
        match colours {
            0 => 1usize << bits,
            entries => entries as usize,
        }
    } else {
        0
    };

    let file_size = 14usize.checked_add(dib.len())?;
    let file_size_u32 = u32::try_from(file_size).ok()?;
    let palette_bytes = palette.checked_mul(4)?;
    let pixel_offset = 14usize
        .checked_add(header)?
        .checked_add(masks)?
        .checked_add(palette_bytes)?;
    let pixel_offset_u32 = u32::try_from(pixel_offset).ok()?;

    let mut file = Vec::with_capacity(file_size);
    file.extend_from_slice(b"BM");
    file.extend_from_slice(&file_size_u32.to_le_bytes());
    file.extend_from_slice(&[0u8; 4]);
    file.extend_from_slice(&pixel_offset_u32.to_le_bytes());
    file.extend_from_slice(dib);

    Some(file)
}

/// Frame size in pixels (`IWICBitmapFrameDecode::GetSize`); zero width or height -> `None`.
fn frame_size(frame: &IWICBitmapFrameDecode) -> Option<(u32, u32)> {
    let (mut width, mut height) = (0u32, 0u32);
    unsafe { frame.GetSize(&mut width, &mut height) }.ok()?;

    (width > 0 && height > 0).then_some((width, height))
}

/// Decode `frame` to exactly `width`×`height` BGRA top-down (4 B/px).
///
/// ORDER: (1) `native_scaled_bitmap` at the exact box -> `copy_pixels`; (2) native size larger
/// than the box in either dimension -> WIC `scale_pixels` (`HighQualityCubic`, pixels already
/// BGRA); (3) no native scaled decode -> `convert_to_bgra` then WIC scaler. Every path returns
/// `width * height * 4` bytes; any failing step -> `None`.
fn scaled_pixels(frame: &IWICBitmapFrameDecode, width: u32, height: u32) -> Option<Vec<u8>> {
    match native_scaled_bitmap(frame, width, height) {
        // Native size == requested box: copy only.
        Some(bitmap) if bitmap_size(&bitmap) == Some((width, height)) => {
            copy_pixels(&bitmap, width, height)
        }

        // Native size exceeds the box in at least one dimension: finish with WIC's
        // HighQualityCubic scaler; pixels are already BGRA (checked in native_scaled_bitmap).
        Some(bitmap) => {
            let factory = factory()?;
            scale_pixels(&factory, &bitmap, width, height)
        }

        // No native scaled decode: convert the frame to BGRA, then scale.
        None => {
            let factory = factory()?;
            let converter = convert_to_bgra(&factory, frame)?;

            scale_pixels(&factory, &converter, width, height)
        }
    }
}

/// The codec's own scaled decode via `IWICBitmapSourceTransform`, or `None` to fall back to
/// the frame path (`scaled_pixels`).
///
/// CONTRACT: returns a BGRA bitmap of the codec's closest size (>= requested in both
/// dimensions). `None` when the frame lacks `IWICBitmapSourceTransform`, `GetClosestSize`
/// returns a width or height below the requested box, `GetClosestPixelFormat` cannot produce
/// `GUID_WICPixelFormat32bppBGRA`, `CopyPixels` fails, or `CreateBitmapFromMemory` fails.
fn native_scaled_bitmap(
    frame: &IWICBitmapFrameDecode,
    width: u32,
    height: u32,
) -> Option<IWICBitmap> {
    let transform = frame.cast::<IWICBitmapSourceTransform>().ok()?;

    // In/out: starts at the wanted box; WIC overwrites with its closest supported size
    // (codec-defined; not necessarily a clean fraction). Below the box -> let the scaler do it.
    let (mut scaled_width, mut scaled_height) = (width, height);
    unsafe { transform.GetClosestSize(&mut scaled_width, &mut scaled_height) }.ok()?;

    // Reject a size below the box in either dimension: the scaler produces better output.
    if scaled_width < width || scaled_height < height {
        return None;
    }

    // In/out: request BGRA; anything else falls back to the convert+scale path.
    let mut format = GUID_WICPixelFormat32bppBGRA;
    unsafe { transform.GetClosestPixelFormat(&mut format) }.ok()?;
    if format != GUID_WICPixelFormat32bppBGRA {
        return None;
    }

    let stride = scaled_width.checked_mul(4)?;
    let mut pixels = vec![0u8; stride as usize * scaled_height as usize];

    unsafe {
        // WICBitmapTransformRotate0: orientation is the caller's job (see module doc).
        transform
            .CopyPixels(
                std::ptr::null(),
                scaled_width,
                scaled_height,
                &GUID_WICPixelFormat32bppBGRA,
                WICBitmapTransformRotate0,
                stride,
                &mut pixels,
            )
            .ok()?
    };

    let factory = factory()?;
    unsafe {
        factory
            .CreateBitmapFromMemory(
                scaled_width,
                scaled_height,
                &GUID_WICPixelFormat32bppBGRA,
                stride,
                &pixels,
            )
            .ok()
    }
}

/// Convert `frame` to 32-bit BGRA through WIC's `IWICFormatConverter`
/// (`WICBitmapDitherTypeNone`, custom palette, alpha threshold 0.0), handling any codec pixel
/// format (10-bit, wide-gamut, alpha or none); `None` if converter creation or `Initialize`
/// fails.
fn convert_to_bgra(
    factory: &IWICImagingFactory,
    frame: &IWICBitmapFrameDecode,
) -> Option<IWICFormatConverter> {
    let converter: IWICFormatConverter = unsafe { factory.CreateFormatConverter() }.ok()?;

    unsafe {
        converter
            .Initialize(
                frame,
                &GUID_WICPixelFormat32bppBGRA,
                WICBitmapDitherTypeNone,
                None,
                0.0,
                WICBitmapPaletteTypeCustom,
            )
            .ok()?
    };

    Some(converter)
}

/// Scale `source` into exactly `width`×`height` BGRA via `IWICBitmapScaler` with
/// `WICBitmapInterpolationModeHighQualityCubic`, then copy out (`copy_pixels`).
///
/// ORDER: `scaler.Initialize` must succeed before `CopyPixels`; any failure -> `None`.
fn scale_pixels(
    factory: &IWICImagingFactory,
    source: &IWICBitmapSource,
    width: u32,
    height: u32,
) -> Option<Vec<u8>> {
    let scaler: IWICBitmapScaler = unsafe { factory.CreateBitmapScaler() }.ok()?;

    unsafe {
        scaler
            .Initialize(
                source,
                width,
                height,
                WICBitmapInterpolationModeHighQualityCubic,
            )
            .ok()?
    };

    copy_pixels(&scaler, width, height)
}

/// Copy `source`'s pixels at exactly `width`×`height` into a new BGRA top-down buffer.
///
/// CONTRACT: `stride = width * 4` (checked), buffer `stride * height`; a null source rect
/// copies the whole source; stride overflow or `CopyPixels` failure -> `None`.
fn copy_pixels(source: &IWICBitmapSource, width: u32, height: u32) -> Option<Vec<u8>> {
    let stride = width.checked_mul(4)?;
    let mut pixels = vec![0u8; stride as usize * height as usize];

    unsafe { source.CopyPixels(std::ptr::null(), stride, &mut pixels) }.ok()?;

    Some(pixels)
}

/// `source.GetSize()` in pixels; unlike `frame_size`, does not reject zero dimensions.
fn bitmap_size(source: &IWICBitmapSource) -> Option<(u32, u32)> {
    let (mut width, mut height) = (0u32, 0u32);
    unsafe { source.GetSize(&mut width, &mut height) }.ok()?;

    Some((width, height))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::PathBuf;
    use windows::Graphics::Imaging::{BitmapAlphaMode, BitmapEncoder, BitmapPixelFormat};
    use windows::Storage::Streams::{DataReader, InMemoryRandomAccessStream};

    /// Probe picture colour, and per-channel tolerance for a lossy codec
    /// (`|channel - expected| <= PROBE_TOLERANCE`).
    const PROBE_RED: u8 = 200;
    const PROBE_GREEN: u8 = 90;
    const PROBE_BLUE: u8 = 40;
    const PROBE_TOLERANCE: i32 = 12;

    /// `is_codec_file` matches `CODEC_EXTENSIONS` case-insensitively and rejects non-codec
    /// names, bare extension names and compound names like `picture.heic.txt`.
    #[test]
    fn claims_the_names_windows_has_a_codec_for() {
        for name in [
            "picture.avif",
            "picture.dds",
            "picture.DDS",
            "picture.HEIC",
            "picture.heif",
            "picture.jxl",
            "picture.webp",
            "picture.WEBP",
            "picture.dib",
            "picture.cur",
            "picture.icon",
            "picture.jxr",
            "picture.wdp",
            "picture.heics",
            "picture.NEF",
            "picture.cr2",
            "picture.dng",
            "picture.raw",
        ] {
            assert!(is_codec_file(Path::new(name)), "{name}");
        }

        for name in [
            "picture.png",
            "picture.jpg",
            "picture.heic.txt",
            "heic",
            "picture.xcf",
            "picture.miff",
        ] {
            assert!(!is_codec_file(Path::new(name)), "{name}");
        }
    }

    /// A garbage `.heic` and a missing `.heic` both answer `None` from `dimensions` and
    /// `decode` (what a machine without the HEIF codec answers with).
    #[test]
    fn a_file_no_codec_can_read_is_no_picture() {
        let folder = std::env::temp_dir().join("rust-hover-preview-wic-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let path = folder.join("not-a-picture.heic");
        std::fs::write(&path, b"this is not a HEIF file at all").expect("a written file");

        assert_eq!(dimensions(&path), None);
        assert_eq!(decode(&path, 16, 16), None);
        assert_eq!(dimensions(&folder.join("missing.heic")), None);
    }

    /// A `.heic` written by the machine's HEIF encoder is measured at its own size (64×48) and
    /// decoded at the requested 16×12 box (BGRA, 4 B/px), channels within `PROBE_TOLERANCE`,
    /// alpha 255; a `\\?\` verbatim path decodes identically when the temp path is a plain
    /// drive path (not UNC).
    ///
    /// Stands down (returns) when `write_probe_heic` is `None` (encoder missing or read-only).
    /// Writes `probe.heic` to `%TEMP%\rust-hover-preview-wic-tests` and leaves it for the
    /// ignored hover probe (`src/ui/preview_window/tests/probes.rs::app_hover_probe` via
    /// `RHP_APP_PROBE`).
    #[test]
    fn decodes_a_heic_written_by_the_windows_codec() {
        initialize_apartment();

        let (file_width, file_height) = (64u32, 48u32);
        let Some(path) = write_probe_heic(file_width, file_height) else {
            return;
        };

        assert_eq!(
            dimensions(&path),
            Some((file_width, file_height)),
            "the frame's own size is what the layout is placed from"
        );

        // 16×12 is a quarter of the file in each direction: the codec decodes at the preview
        // box, not the file's size.
        let (preview_width, preview_height) = (16u32, 12u32);
        let pixels = decode(&path, preview_width, preview_height).expect("a decoded preview");

        assert_eq!(
            pixels.len(),
            (preview_width * preview_height * 4) as usize,
            "four bytes to the pixel, at the box that was asked for"
        );

        for (index, pixel) in pixels.as_chunks::<4>().0.iter().enumerate() {
            let (blue, green, red, alpha) = (pixel[0], pixel[1], pixel[2], pixel[3]);
            let distance =
                |channel: u8, expected: u8| (i32::from(channel) - i32::from(expected)).abs();

            assert!(
                distance(red, PROBE_RED) <= PROBE_TOLERANCE
                    && distance(green, PROBE_GREEN) <= PROBE_TOLERANCE
                    && distance(blue, PROBE_BLUE) <= PROBE_TOLERANCE,
                "pixel {index} came back as ({red}, {green}, {blue})"
            );
            assert_eq!(
                alpha, 255,
                "an opaque picture stays opaque at pixel {index}"
            );
        }

        // The Shell hands paths over in verbatim form (`\\?\...`); WIC opens by the filename
        // API, so the verbatim form must decode identically (guarded against UNC and relative
        // temp dirs).
        if path.is_absolute() && !path.to_string_lossy().starts_with(r"\\") {
            let verbatim = PathBuf::from(format!(r"\\?\{}", path.display()));

            assert_eq!(
                decode(&verbatim, preview_width, preview_height).as_deref(),
                Some(pixels.as_slice()),
                "a verbatim path is read the same way"
            );
        }
    }

    /// Encode a solid `PROBE_*` picture (RGBA8, straight alpha, 96 DPI) through WinRT
    /// `BitmapEncoder::HeifEncoderId` and write it to
    /// `%TEMP%\rust-hover-preview-wic-tests\probe.heic`; `None` if the HEIF encoder is missing
    /// or any encode/write step fails (the test above then stands down).
    fn write_probe_heic(width: u32, height: u32) -> Option<PathBuf> {
        let format = BitmapEncoder::HeifEncoderId().ok()?;
        let pixels: Vec<u8> = std::iter::repeat_n(
            [PROBE_RED, PROBE_GREEN, PROBE_BLUE, 255],
            (width * height) as usize,
        )
        .flatten()
        .collect();

        let stream = InMemoryRandomAccessStream::new().ok()?;
        let encoder = BitmapEncoder::CreateAsync(format, &stream)
            .ok()?
            .get()
            .ok()?;
        encoder
            .SetPixelData(
                BitmapPixelFormat::Rgba8,
                BitmapAlphaMode::Straight,
                width,
                height,
                96.0,
                96.0,
                &pixels,
            )
            .ok()?;
        encoder.FlushAsync().ok()?.get().ok()?;

        let bytes = read_stream_bytes(&stream)?;
        let folder = std::env::temp_dir().join("rust-hover-preview-wic-tests");
        std::fs::create_dir_all(&folder).ok()?;
        let path = folder.join("probe.heic");
        std::fs::write(&path, bytes).ok()?;

        Some(path)
    }

    /// Hand-built `.dib` (`everywhere = true`: asserted) and `.cur` (`everywhere = false`:
    /// skipped if WIC returns `None`, as on a machine without that codec) decode through WIC.
    ///
    /// Built by the helpers below rather than carried as fixtures, because the test asserts
    /// the codec reads the format as written. Checks `is_codec_file`, `dimensions` == (2, 2),
    /// `decode` length `2 * 2 * 4`, and the first pixel BGRA `[PROBE_BLUE, PROBE_GREEN,
    /// PROBE_RED, 255]`.
    #[test]
    fn decodes_a_bitmap_resource_and_a_cursor_where_the_codec_is_there() {
        initialize_apartment();

        let folder = std::env::temp_dir().join("rust-hover-preview-wic-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let (width, height) = (2u32, 2u32);
        let probes = [
            ("probe.dib", device_independent_bitmap(width, height), true),
            ("probe.cur", cursor(width, height), false),
        ];

        for (name, bytes, everywhere) in probes {
            let path = folder.join(name);
            std::fs::write(&path, bytes).expect("a written picture");

            assert!(
                is_codec_file(&path),
                "`{name}` is a name the codec is asked about"
            );

            let Some(measured) = dimensions(&path) else {
                assert!(
                    !everywhere,
                    "`{name}` is read by the codec every Windows has"
                );
                continue;
            };

            assert_eq!(
                measured,
                (width, height),
                "`{name}` is measured from its own frame"
            );

            let pixels = decode(&path, width, height)
                .unwrap_or_else(|| panic!("`{name}` decodes at the box it was asked for"));
            assert_eq!(
                pixels.len(),
                (width * height * 4) as usize,
                "four bytes to the pixel for `{name}`"
            );
            assert_eq!(
                &pixels[..4],
                &[PROBE_BLUE, PROBE_GREEN, PROBE_RED, 255],
                "`{name}` comes back in the order the frame is composed in"
            );
        }
    }

    /// A 3-entry icon (16/32/48 px, distinct colour each, smallest first) is measured and
    /// decoded from its largest entry (`its_largest_frame`), not frame 0: `dimensions` ==
    /// (48, 48), and `decode(48, 48)` / `decode(12, 12)` both start with the 48 px entry's
    /// pixel bytes. Skips when the icon codec returns `None`.
    #[test]
    fn reads_the_largest_entry_of_an_icon() {
        initialize_apartment();

        let folder = std::env::temp_dir().join("rust-hover-preview-wic-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let entries = [
            (16u32, [PROBE_BLUE, PROBE_GREEN, PROBE_RED, 255]),
            (32, [PROBE_RED, PROBE_GREEN, PROBE_BLUE, 255]),
            (48, [PROBE_GREEN, PROBE_RED, PROBE_BLUE, 255]),
        ];
        let path = folder.join("probe.ico");
        std::fs::write(&path, icon(&entries)).expect("a written icon");

        let Some(measured) = dimensions(&path) else {
            // Skip on a machine whose icon codec cannot read hand-built entries (same
            // stand-down as the cursor test above).
            return;
        };

        assert_eq!(
            measured,
            (48, 48),
            "the largest entry is what the layout is placed from"
        );

        let pixels = decode(&path, 48, 48).expect("the largest entry decodes");
        assert_eq!(
            &pixels[..4],
            &entries[2].1,
            "the pixels are the largest entry's rather than the smallest one's"
        );

        // Scaled down (preview box smaller than the icon): still the largest entry's colour.
        let small = decode(&path, 12, 12).expect("the largest entry scales down");
        assert_eq!(small.len(), 12 * 12 * 4);
        assert_eq!(&small[..4], &entries[2].1);
    }

    /// Build an `.ico` from `(size, colour)` entries: `ICONDIR` (reserved 0, type 1 = icon,
    /// count), one 16-byte `ICONDIRENTRY` each (u8 width/height, 0 colour count/reserved, u16
    /// planes 0, u16 bit count 0, u32 bytes, u32 offset from file start), then the images.
    /// Each image is a 32-bit `masked_bitmap` (header height doubled for the AND mask), no PNG.
    fn icon(entries: &[(u32, [u8; 4])]) -> Vec<u8> {
        let directory = 6 + entries.len() * 16;
        let mut images = Vec::new();
        let mut directory_entries = Vec::new();

        for (size, colour) in entries {
            let offset = (directory + images.len()) as u32;
            let image = masked_bitmap(*size, *colour);

            directory_entries.extend_from_slice(&[*size as u8, *size as u8, 0, 0]);
            directory_entries.extend_from_slice(&0u16.to_le_bytes());
            directory_entries.extend_from_slice(&0u16.to_le_bytes());
            directory_entries.extend_from_slice(&(image.len() as u32).to_le_bytes());
            directory_entries.extend_from_slice(&offset.to_le_bytes());

            images.extend_from_slice(&image);
        }

        // `ICONDIR` = reserved(2)=0, type(2)=1 icon, count(2), then entries, then images.
        let mut bytes = Vec::with_capacity(directory + images.len());
        bytes.extend_from_slice(&0u16.to_le_bytes());
        bytes.extend_from_slice(&1u16.to_le_bytes());
        bytes.extend_from_slice(&(entries.len() as u16).to_le_bytes());
        bytes.extend_from_slice(&directory_entries);
        bytes.extend_from_slice(&images);

        bytes
    }

    /// One icon entry: 32-bit `BITMAPINFOHEADER` with `biHeight = 2 * size` (XOR pixels + AND
    /// mask), `size * size` BGRA pixels of `colour`, then a clear AND mask row-padded to 4
    /// bytes (`mask_row = ceil(size / 32) * 4`).
    fn masked_bitmap(size: u32, colour: [u8; 4]) -> Vec<u8> {
        let mut bytes = bitmap_info_header(size, size * 2, 32);

        for _ in 0..size {
            for _ in 0..size {
                bytes.extend_from_slice(&colour);
            }
        }

        let mask_row = (size as usize).div_ceil(32) * 4;
        bytes.extend(std::iter::repeat_n(0u8, mask_row * size as usize));

        bytes
    }

    /// A 24-bit uncompressed `.dib` body: 40-byte `BITMAPINFOHEADER`, then rows padded to 4
    /// bytes (`ceil(width * 3 / 4) * 4`) in BGR pixel order.
    fn device_independent_bitmap(width: u32, height: u32) -> Vec<u8> {
        // 24-bit rows pad to 4 bytes and are stored bottom-up; the solid colour makes row
        // order irrelevant to what is read back.
        let row = (width as usize * 3).div_ceil(4) * 4;
        let mut bytes = bitmap_info_header(width, height, 24);

        for _ in 0..height {
            let mut pixels = vec![0u8; row];
            for column in 0..width as usize {
                pixels[column * 3..column * 3 + 3].copy_from_slice(&[
                    PROBE_BLUE,
                    PROBE_GREEN,
                    PROBE_RED,
                ]);
            }
            bytes.extend_from_slice(&pixels);
        }

        bytes
    }

    /// Build a 1-image `.cur`: `ICONDIR` (reserved 0, type 2 = cursor, count 1), a 16-byte
    /// entry (u8 width/height, 0 colour count/reserved, u16 hotspot x=0, u16 hotspot y=0, u32
    /// image bytes, u32 offset 22), then the 32-bit image (header height doubled for the AND
    /// mask, clear mask).
    fn cursor(width: u32, height: u32) -> Vec<u8> {
        let image = {
            let mut bytes = bitmap_info_header(width, height * 2, 32);

            for _ in 0..height {
                for _ in 0..width {
                    bytes.extend_from_slice(&[PROBE_BLUE, PROBE_GREEN, PROBE_RED, 255]);
                }
            }

            // Clear AND mask: every pixel drawn through rather than left out (alpha stays 255).
            let mask_row = (width as usize).div_ceil(32) * 4;
            bytes.extend(std::iter::repeat_n(0u8, mask_row * height as usize));

            bytes
        };

        // `ICONDIR` = reserved(2)=0, type(2)=2 cursor, count(2)=1; entry hotspot (0, 0);
        // image starts at offset 22 (6 + 16).
        let mut bytes = Vec::with_capacity(22 + image.len());
        bytes.extend_from_slice(&0u16.to_le_bytes());
        bytes.extend_from_slice(&2u16.to_le_bytes());
        bytes.extend_from_slice(&1u16.to_le_bytes());
        bytes.extend_from_slice(&[width as u8, height as u8, 0, 0]);
        bytes.extend_from_slice(&0u16.to_le_bytes());
        bytes.extend_from_slice(&0u16.to_le_bytes());
        bytes.extend_from_slice(&(image.len() as u32).to_le_bytes());
        bytes.extend_from_slice(&22u32.to_le_bytes());
        bytes.extend_from_slice(&image);

        bytes
    }

    /// Build a 40-byte uncompressed `BITMAPINFOHEADER`: `biSize` 40, width/height i32, planes
    /// 1, `bitCount`, compression 0, `biSizeImage = stride * height` (`stride =
    /// ceil(width * bits / 8)` padded to 4 bytes), then 16 zero bytes (ppm x/y, `biClrUsed`,
    /// `biClrImportant`).
    fn bitmap_info_header(width: u32, height: u32, bits: u16) -> Vec<u8> {
        let stride = (width as usize * bits as usize).div_ceil(8).div_ceil(4) * 4;
        let image_size = stride * height as usize;

        let mut bytes = Vec::with_capacity(40);
        bytes.extend_from_slice(&40u32.to_le_bytes());
        bytes.extend_from_slice(&(width as i32).to_le_bytes());
        bytes.extend_from_slice(&(height as i32).to_le_bytes());
        bytes.extend_from_slice(&1u16.to_le_bytes());
        bytes.extend_from_slice(&bits.to_le_bytes());
        bytes.extend_from_slice(&0u32.to_le_bytes());
        bytes.extend_from_slice(&(image_size as u32).to_le_bytes());
        bytes.extend_from_slice(&[0u8; 16]);

        bytes
    }

    /// Read a WinRT `InMemoryRandomAccessStream` whole; same routine as
    /// `src/readers/pdf_preview.rs::read_stream_bytes`. `None` on zero length or any WinRT step
    /// failure (`GetInputStreamAt`, `CreateDataReader`, `LoadAsync`, `ReadBytes`).
    fn read_stream_bytes(stream: &InMemoryRandomAccessStream) -> Option<Vec<u8>> {
        let length = stream.Size().ok()? as usize;
        if length == 0 {
            return None;
        }

        let input = stream.GetInputStreamAt(0).ok()?;
        let reader = DataReader::CreateDataReader(&input).ok()?;
        reader.LoadAsync(length as u32).ok()?.get().ok()?;

        let mut bytes = vec![0u8; length];
        reader.ReadBytes(&mut bytes).ok()?;

        Some(bytes)
    }

    /// Budget bound = exact peak `2 * len + 14`: accepted at the exact byte, rejected one
    /// byte less; a `u32::MAX` `biSize` or `u32::MAX` `biClrUsed` (8-bit) is rejected by the
    /// checked arithmetic in `build_bmp_from_dib`.
    #[test]
    fn dib_resource_rejects_budget_exceeded_and_header_overflow() {
        let dir = std::env::temp_dir().join("rhp-wic-dib-guard-tests");
        let _ = std::fs::create_dir_all(&dir);
        let path = dir.join("tiny.dib");

        let mut valid_dib = bitmap_info_header(2, 2, 32);
        valid_dib.extend_from_slice(&[0u8; 16]);
        std::fs::write(&path, &valid_dib).expect("write dib");

        let exact_peak = (valid_dib.len() as u64) * 2 + 14;
        assert!(
            bitmap_resource_bytes_within(&path, exact_peak).is_some(),
            "exact 2x + 14 budget should succeed"
        );
        assert!(
            bitmap_resource_bytes_within(&path, exact_peak - 1).is_none(),
            "budget below 2x + 14 peak must reject before allocating"
        );

        // u32::MAX biSize overflows the pixel offset -> rejected by checked arithmetic.
        let mut overflow_header = valid_dib.clone();
        overflow_header[0..4].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(build_bmp_from_dib(&overflow_header).is_none());

        // 8-bit palette with u32::MAX colours: palette * 4 overflows u32 -> rejected.
        let mut overflow_palette = bitmap_info_header(2, 2, 8);
        overflow_palette[32..36].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(build_bmp_from_dib(&overflow_palette).is_none());

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// `factory()` on a fresh `std::thread::spawn` thread (the kind
    /// `src/ui/preview_window/hover_facts.rs::spawn_measure_probe` uses for layout measures)
    /// calls `initialize_apartment` itself and returns `Some`.
    #[test]
    fn a_factory_is_made_on_a_thread_with_no_apartment_of_its_own() {
        let made = std::thread::spawn(|| factory().is_some())
            .join()
            .expect("the measuring thread");

        assert!(made, "a factory is made on a fresh thread");
    }

    /// The system sRGB ICM (`sRGB Color Space Profile.icm` under
    /// `System32\spool\drivers\color`): `transforms_identically` on its 32³ lattice returns
    /// `Some(true)`, and `to_srgb` on a 64×17 BGRA gradient returns `None` (callers keep
    /// pixels). Skips when `SystemRoot`, the profile or `factory()` is missing.
    #[test]
    fn an_srgb_profile_is_the_identity_transform() {
        let Some(root) = std::env::var_os("SystemRoot") else {
            return;
        };
        let profile_path = PathBuf::from(root)
            .join("System32")
            .join("spool")
            .join("drivers")
            .join("color")
            .join("sRGB Color Space Profile.icm");
        let Ok(profile) = std::fs::read(&profile_path) else {
            return;
        };

        let Some(factory) = factory() else {
            return;
        };
        let (width, height) = (64u32, 17u32);
        let mut pixels = Vec::with_capacity((width * height * 4) as usize);
        for y in 0..height {
            for x in 0..width {
                pixels.extend_from_slice(&[
                    (x * 4) as u8,
                    (y * 15) as u8,
                    ((x + y) * 3) as u8,
                    255,
                ]);
            }
        }

        let identity = unsafe {
            let source = factory.CreateColorContext().expect("source context");
            source.InitializeFromMemory(&profile).expect("profile");
            let destination = factory.CreateColorContext().expect("destination context");
            destination.InitializeFromExifColorSpace(1).expect("sRGB");
            transforms_identically(&factory, &source, &destination)
        };
        assert_eq!(
            identity,
            Some(true),
            "the machine's sRGB profile transforms every lattice colour to itself"
        );
        assert_eq!(
            to_srgb(&pixels, width, height, &profile),
            None,
            "and the conversion keeps the pixels it was given"
        );
    }

    /// `release_factory` clears this thread's `FACTORY` slot (`Some` -> `None`) after
    /// `factory()` populated it; it does not call `CoUninitialize` (the apartment stays).
    #[test]
    fn releasing_the_factory_gives_the_threads_codec_entry_point_back() {
        let _ = factory();
        assert!(
            FACTORY.with(|slot| slot.borrow().is_some()),
            "the thread holds its imaging factory"
        );

        release_factory();

        assert!(
            FACTORY.with(|slot| slot.borrow().is_none()),
            "and releases it once nothing is on screen"
        );
    }
}
