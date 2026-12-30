//! Encapsulated PostScript (`.eps`) preview extraction: reads only the preview embedded in the
//! file, never interprets PostScript.
//!
//! Two shapes, tried in order by `preview`:
//! - DOS EPS binary container (`container_preview`): starts with `WINDOWS_SIGNATURE`; the 30-byte
//!   header (`WINDOWS_HEADER`) holds little-endian u32 offset/length pairs for the PostScript
//!   program (4/8), a WMF metafile preview (12/16) and a TIFF preview (20/24), plus a 2-byte
//!   checksum at 28. The metafile section is preferred over TIFF; either may be absent.
//! - Comment block (`comment_preview`): hex lines after `%BeginPreview` (also matches the DSC
//!   spelling `%%BeginPreview`) up to `%EndPreview` or a non-hex line.
//!
//! Preview kind (`preview_kind`): metafile records
//! (`src/readers/metafile_image.rs::is_metafile_records`, replayed at any target size) take
//! precedence over a TIFF picture
//! (`II*\0` / `MM\0*`), which goes to the `image` crate (`picture_frame`) or, for one shape it
//! rejects, to `Palette` (`palette_frame`).
//!
//! GOTCHA: the TIFF shape decoded here rather than by `image` is an 8-bit palette index
//! (photometric 3) with an optional second 8-bit alpha sample, uncompressed or PackBits; the
//! `image` decoder rejects palette TIFFs that carry an alpha sample.
//!
//! A file with neither preview section (plain PostScript from plotting/typesetting tools,
//! converters, newer Illustrator) yields `None`, like any format without a reader.

use crate::config::config::{decode_budget_bytes, frame_bytes_within_budget, image_decode_limits};
use crate::readers::metafile_image;
use once_cell::sync::Lazy;
use std::fs::{self, File};
use std::io::{Read, Seek, SeekFrom};
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::SystemTime;

/// DOS EPS binary header magic; plain PostScript files never start with it.
const WINDOWS_SIGNATURE: [u8; 4] = [0xC5, 0xD0, 0xD3, 0xC6];
/// DOS EPS header size and field layout (offsets in bytes; offsets/lengths are little-endian u32):
/// magic 0..4, PostScript 4..12, WMF preview 12..20, TIFF preview 20..28, checksum 28..30.
const WINDOWS_HEADER: usize = 30;
/// Max bytes read from the file head to find and parse a `%BeginPreview` comment block (1 MiB).
/// UNIT: bytes; the block sits at the top of the PostScript program.
const COMMENT_PROBE_BYTES: usize = 1 << 20;
/// DSC preview-block markers; `PREVIEW_BEGIN` is searched as a substring (so `%%BeginPreview`
/// matches) and `PREVIEW_END` is matched after one optional `%` is stripped.
const PREVIEW_BEGIN: &[u8] = b"%BeginPreview";
const PREVIEW_END: &[u8] = b"%EndPreview";

/// Capacity of `DIMENSIONS`; `BoundedCache::insert` evicts the LRU entry when full.
const DIMENSION_CACHE_MAX_ENTRIES: usize = 512;

/// Cache key for a measured preview size: path, mtime and byte length (a rewrite changes it).
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
struct DimensionKey {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
}

/// Preview sizes memoized by `DimensionKey`; `None` caches "no preview" so a preview-less `.eps` is
/// not re-probed on every hover.
type DimensionCache = crate::cache::BoundedCache<DimensionKey, Option<(u32, u32)>>;

static DIMENSIONS: Lazy<Mutex<DimensionCache>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(DIMENSION_CACHE_MAX_ENTRIES)));

/// Clear the size cache; called by the away flush (`src/app/away_flush.rs::flush_the_caches`).
/// Next hover re-probes the file.
pub(crate) fn clear_dimensions() {
    if let Ok(mut cache) = DIMENSIONS.lock() {
        cache.clear();
    }
}

/// Size `(width, height)` the preview embedded in `path` declares, from cache or probed fresh.
/// CONTRACT: both hits and `None` (no preview) are memoized in `DIMENSIONS` under `dimension_key`.
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    let key = dimension_key(path);
    if let Ok(mut cache) = DIMENSIONS.lock() {
        if let Some(cached) = cache.get(&key) {
            return *cached;
        }
    }

    let dimensions = probe_dimensions(path);
    remember_dimensions(key, dimensions);

    dimensions
}

/// Draw the embedded preview of `path` into `width` x `height`, returned as top-down BGRA
/// (4 bytes/pixel: B, G, R, A).
/// CONTRACT: `None` if either dimension is 0, no preview is present, or decode/resample fails.
pub fn decode(path: &Path, width: u32, height: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 {
        return None;
    }

    let preview = preview(path)?;

    draw(&preview, width, height)
}

/// Uncached size measurement: metafile record bounds (`metafile_image::records_dimensions`) or the
/// picture header (`picture_dimensions`).
fn probe_dimensions(path: &Path) -> Option<(u32, u32)> {
    let preview = preview(path)?;

    match preview {
        Preview::Metafile(records) => metafile_image::records_dimensions(&records),
        Preview::Picture(picture) => picture_dimensions(&picture),
    }
}

/// Embedded preview of `path`: `container_preview` (metafile section, then TIFF) or, failing that,
/// `comment_preview` (hex block).
/// CONTRACT: container path reads the 30-byte DOS header plus one section; the comment path reads at
/// most `COMMENT_PROBE_BYTES` from the file head.
fn preview(path: &Path) -> Option<Preview> {
    container_preview(path).or_else(|| comment_preview(path))
}

/// Windows container preview: WMF metafile section (offset field 12, length field 16) first, then
/// TIFF section (offset 20, length 24); `None` if the signature does not match or no valid section
/// is named.
/// CONTRACT: each offset/length is validated before use: `size != 0`, `size <= decode_budget_bytes()`,
/// `at + size <= file length` (checked add); a header pointing past EOF or over budget yields no
/// preview, never a read at that offset. A present-but-invalid metafile section falls through to
/// the TIFF section.
fn container_preview(path: &Path) -> Option<Preview> {
    let mut file = File::open(path).ok()?;
    let mut header = [0u8; WINDOWS_HEADER];
    file.read_exact(&mut header).ok()?;

    if header[..4] != WINDOWS_SIGNATURE {
        return None;
    }

    let length = fs::metadata(path).ok()?.len();
    let field = |at: usize| {
        u32::from_le_bytes([header[at], header[at + 1], header[at + 2], header[at + 3]]) as u64
    };
    let mut section = |offset: usize, length_at: usize| -> Option<Vec<u8>> {
        let at = field(offset);
        let size = field(length_at);
        if size == 0 || size > decode_budget_bytes() || at.checked_add(size)? > length {
            return None;
        }

        file.seek(SeekFrom::Start(at)).ok()?;
        let mut bytes = vec![0u8; size as usize];
        file.read_exact(&mut bytes).ok()?;

        Some(bytes)
    };

    if let Some(records) = section(12, 16) {
        return Some(Preview::Metafile(records));
    }

    section(20, 24).map(Preview::Picture)
}

/// Hex comment-block preview (Mac writer): skip the `%BeginPreview:` header line, then collect hex
/// lines until one starts with `%EndPreview` or is not all ASCII hex digits.
/// CONTRACT: an optional leading `%` and trailing `\r` are stripped from each line, blank lines
/// are skipped, an odd trailing hex digit is ignored (`as_chunks::<2>`). Returns `None` if no
/// `%BeginPreview` is in the probed head or `preview_kind` does not recognize the bytes.
fn comment_preview(path: &Path) -> Option<Preview> {
    let mut head = Vec::new();
    File::open(path)
        .ok()?
        .take(COMMENT_PROBE_BYTES as u64)
        .read_to_end(&mut head)
        .ok()?;

    let head = &head[..];
    let start = find(head, PREVIEW_BEGIN)? + PREVIEW_BEGIN.len();

    // The `%BeginPreview:` header line carries the preview's claimed width/height/bits/line count;
    // it is stepped over and only the hex payload after it is used.
    let mut lines = head[start..].split(|byte| *byte == b'\n');
    lines.next()?;

    let mut digits: Vec<u8> = Vec::new();
    for line in lines {
        let line = line.strip_prefix(b"%").unwrap_or(line);
        let line = line.strip_suffix(b"\r").unwrap_or(line);

        if line.starts_with(PREVIEW_END) {
            break;
        }
        if line.is_empty() {
            continue;
        }
        if !line.iter().all(|byte| byte.is_ascii_hexdigit()) {
            break;
        }

        digits.extend_from_slice(line);
    }

    let mut picture = Vec::with_capacity(digits.len() / 2);
    for pair in digits.as_chunks::<2>().0 {
        let (high, low) = (hex(pair[0])?, hex(pair[1])?);
        picture.push(high << 4 | low);
    }

    preview_kind(picture)
}

/// Classify raw preview bytes: metafile records (`metafile_image::is_metafile_records`) first, else
/// a TIFF (`II*\0` or `MM\0*`); anything else -> `None` (the format carries no kind label).
fn preview_kind(picture: Vec<u8>) -> Option<Preview> {
    if metafile_image::is_metafile_records(&picture) {
        return Some(Preview::Metafile(picture));
    }

    let header = picture.get(..4)?;
    let is_tiff = matches!(
        [header[0], header[1], header[2], header[3]],
        [0x49, 0x49, 0x2A, 0x00] | [0x4D, 0x4D, 0x00, 0x2A]
    );

    is_tiff.then_some(Preview::Picture(picture))
}

/// Draw a preview into `width` x `height` (BGRA top-down): metafile records via
/// `metafile_image::draw_records`, else `picture_frame` then `palette_frame`.
fn draw(preview: &Preview, width: u32, height: u32) -> Option<Vec<u8>> {
    match preview {
        Preview::Metafile(records) => metafile_image::draw_records(records, width, height),
        // Decoder first; `palette_frame` only when it rejects the picture (palette + alpha TIFF).
        Preview::Picture(picture) => {
            picture_frame(picture, width, height).or_else(|| palette_frame(picture, width, height))
        }
    }
}

/// Decode `bytes` with the `image` crate (`with_guessed_format`, `image_decode_limits()`) and
/// resample to `width` x `height` through `frame_from`.
fn picture_frame(bytes: &[u8], width: u32, height: u32) -> Option<Vec<u8>> {
    let mut reader = image::ImageReader::new(std::io::Cursor::new(bytes))
        .with_guessed_format()
        .ok()?;
    reader.limits(image_decode_limits());
    let picture = reader.decode().ok()?;

    frame_from(picture.to_rgba8(), width, height)
}

/// Palette-TIFF path (`Palette::read` -> `Palette::picture` -> `frame_from`) for the shape the
/// `image` decoder rejects: an 8-bit palette index with optional extra 8-bit alpha sample.
fn palette_frame(bytes: &[u8], width: u32, height: u32) -> Option<Vec<u8>> {
    let palette = Palette::read(bytes)?;

    frame_from(palette.picture(bytes)?, width, height)
}

/// Common tail for every picture preview: resize through
/// `src/ui/preview_window/picture_resize.rs::resize_rgba_image` when the size differs, then RGBA ->
/// BGRA in place (`src/ui/preview_window/pixels.rs::rgba_to_bgra_in_place`). Returns top-down BGRA.
fn frame_from(picture: image::RgbaImage, width: u32, height: u32) -> Option<Vec<u8>> {
    let (source_width, source_height) = picture.dimensions();
    let mut pixels = if source_width != width || source_height != height {
        crate::ui::preview_window::resize_rgba_image(&picture, width, height).into_raw()
    } else {
        picture.into_raw()
    };
    crate::ui::preview_window::rgba_to_bgra_in_place(&mut pixels);
    Some(pixels)
}

/// Picture dimensions from its header via `image::ImageReader::into_dimensions`; falls back to
/// `Palette::read` for palette+alpha TIFFs the decoder cannot measure.
fn picture_dimensions(bytes: &[u8]) -> Option<(u32, u32)> {
    let reader = image::ImageReader::new(std::io::Cursor::new(bytes))
        .with_guessed_format()
        .ok()?;

    // Palette+alpha TIFF: the `image` decoder cannot measure it either; answer from its TIFF
    // directory (`Palette::read`).
    reader
        .into_dimensions()
        .ok()
        .or_else(|| Palette::read(bytes).map(|palette| (palette.width, palette.height)))
}

/// Palette-indexed TIFF preview: parsed directory fields plus the 8-bit colour table.
///
/// CONTRACT (`Palette::read`): `II`/`MM` TIFF magic, version 42; photometric 3 (palette); all bits
/// 8; samples 1..=2 (index + optional alpha); planar 1; predictor 1 (absent counts as 1);
/// compression 1 (none) or 32773 (PackBits); `ExtraSamples` (338) present when samples == 2;
/// `ColorMap` (320) exactly 768 entries;
/// strips non-empty and within bounds. Anything else -> `None` (refuse, never guess).
struct Palette {
    width: u32,
    height: u32,
    /// Bytes per pixel: 1 (palette index) or 2 (index + alpha).
    samples: usize,
    /// True when `ExtraSamples[0] == 1` (associated/premultiplied); `picture` un-premultiplies via
    /// `back_out`.
    associated: bool,
    /// TIFF Compression tag (259): `1` = none, `32773` = PackBits.
    compression: u32,
    /// TIFF strips as `(offset, length)` pairs (tags 273/279).
    strips: Vec<(usize, usize)>,
    /// 768 bytes: three runs of 256 8-bit entries (R at 0..256, G at 256..512, B at 512..768),
    /// from the TIFF `ColorMap` u16 entries `>> 8`.
    table: Vec<u8>,
}

/// Byte order of the TIFF directory: `II` = little-endian, `MM` = big-endian.
#[derive(Clone, Copy)]
enum Order {
    Little,
    Big,
}

impl Order {
    fn u16(self, bytes: &[u8], at: usize) -> Option<u16> {
        let pair = [*bytes.get(at)?, *bytes.get(at + 1)?];

        Some(match self {
            Self::Little => u16::from_le_bytes(pair),
            Self::Big => u16::from_be_bytes(pair),
        })
    }

    fn u32(self, bytes: &[u8], at: usize) -> Option<u32> {
        let mut quad = [0u8; 4];
        quad.copy_from_slice(bytes.get(at..at + 4)?);

        Some(match self {
            Self::Little => u32::from_le_bytes(quad),
            Self::Big => u32::from_be_bytes(quad),
        })
    }
}

/// Decode `count` values of `size` bytes (`2` or `4`) from one 12-byte TIFF directory entry:
/// values taking at most 4 bytes are inline at `entry + 8..entry + 12`; otherwise `entry + 8` is a
/// u32 file offset to the values. `None` on out-of-bounds.
fn entry_values(
    order: Order,
    bytes: &[u8],
    entry: usize,
    count: usize,
    size: usize,
) -> Option<Vec<u64>> {
    let length = count.checked_mul(size)?;
    let raw = if length > 4 {
        let at = order.u32(bytes, entry + 8)? as usize;
        bytes.get(at..at.checked_add(length)?)?
    } else {
        bytes.get(entry + 8..entry + 12)?
    };

    match size {
        2 => (0..count)
            .map(|index| order.u16(raw, index * 2).map(u64::from))
            .collect(),
        4 => (0..count)
            .map(|index| order.u32(raw, index * 4).map(u64::from))
            .collect(),
        _ => None,
    }
}

impl Palette {
    /// Parse and validate the TIFF directory; `None` unless every field matches the contract on
    /// `Palette`. Tags read: 256 width, 257 height, 258 bits, 259 compression, 262 photometric, 273
    /// strip offsets, 277 samples, 279 strip lengths, 284 planar, 317 predictor, 320 color map, 338
    /// extra samples; unknown tags and kinds other than 1/3/4 are skipped.
    fn read(bytes: &[u8]) -> Option<Self> {
        let order = match bytes.get(..2)? {
            b"II" => Order::Little,
            b"MM" => Order::Big,
            _ => return None,
        };
        if order.u16(bytes, 2)? != 42 {
            return None;
        }

        let directory = order.u32(bytes, 4)? as usize;
        let count = order.u16(bytes, directory)? as usize;

        let mut width = None;
        let mut height = None;
        let mut bits: Vec<u64> = Vec::new();
        let mut compression = None;
        let mut photometric = None;
        let mut offsets: Vec<u64> = Vec::new();
        let mut lengths: Vec<u64> = Vec::new();
        let mut samples = None;
        let mut planar = None;
        let mut predictor = None;
        let mut extra: Vec<u64> = Vec::new();
        let mut table: Vec<u64> = Vec::new();

        for index in 0..count {
            let entry = directory.checked_add(2 + index * 12)?;
            let tag = order.u16(bytes, entry)?;
            let kind = order.u16(bytes, entry + 2)?;
            let number = order.u32(bytes, entry + 4)? as usize;
            let size = match kind {
                1 => 1,
                3 => 2,
                4 => 4,
                _ => continue,
            };
            let values = || entry_values(order, bytes, entry, number, size);

            match tag {
                256 => width = values()?.first().copied().map(|value| value as u32),
                257 => height = values()?.first().copied().map(|value| value as u32),
                258 => bits = values()?,
                259 => compression = values()?.first().copied().map(|value| value as u32),
                262 => photometric = values()?.first().copied().map(|value| value as u32),
                273 => offsets = values()?,
                277 => samples = values()?.first().copied().map(|value| value as usize),
                279 => lengths = values()?,
                284 => planar = values()?.first().copied().map(|value| value as u32),
                317 => predictor = values()?.first().copied().map(|value| value as u32),
                320 => table = values()?,
                338 => extra = values()?,
                _ => {}
            }
        }

        let (width, height) = (width?, height?);
        let samples = samples?;
        if width == 0 || height == 0 || !(1..=2).contains(&samples) {
            return None;
        }
        // PhotometricInterpretation (262) must be 3 (palette-indexed).
        if photometric != Some(3) {
            return None;
        }
        // BitsPerSample (258): every listed value must be 8; a multi-entry list must cover every
        // sample (`bits.len() == 1` applies one depth to all samples).
        if bits.is_empty()
            || (bits.len() > 1 && bits.len() < samples)
            || bits.iter().any(|bits| *bits != 8)
        {
            return None;
        }
        if planar.unwrap_or(1) != 1 || predictor.unwrap_or(1) != 1 {
            return None;
        }
        let compression = compression.unwrap_or(1);
        if compression != 1 && compression != 32773 {
            return None;
        }
        // ExtraSamples (338) must be present when samples == 2; only value 1 (associated alpha)
        // sets `associated`, anything else is treated as unassociated.
        if samples == 2 && extra.is_empty() {
            return None;
        }
        if table.len() != 768 {
            return None;
        }

        let strips: Vec<(usize, usize)> = offsets
            .iter()
            .zip(&lengths)
            .map(|(at, length)| Some((*at as usize, *length as usize)))
            .collect::<Option<Vec<_>>>()?;
        if strips.is_empty() {
            return None;
        }
        for (at, length) in &strips {
            if at.checked_add(*length)? > bytes.len() {
                return None;
            }
        }

        Some(Self {
            width,
            height,
            samples,
            associated: matches!(extra.first(), Some(1)),
            compression,
            strips,
            // TIFF ColorMap entries are 16-bit (R run, G run, B run); keep the high byte.
            table: table.iter().map(|value| (value >> 8) as u8).collect(),
        })
    }

    /// Assemble RGBA pixels from the strips: concatenate (or PackBits-expand) strips, read each
    /// pixel's index and optional alpha, look up R/G/B at `idx`, `256+idx`, `512+idx`, and
    /// un-premultiply when `associated`.
    /// CONTRACT: `frame_bytes_within_budget(width, height, 4)` is checked before allocating; `None`
    /// on budget reject, short data, or unsupported compression.
    fn picture(&self, bytes: &[u8]) -> Option<image::RgbaImage> {
        // Budget-check the RGBA canvas (`width * height * 4`) before allocating, like every other
        // reader.
        frame_bytes_within_budget(self.width, self.height, 4)?;

        let pixels = (self.width as usize).checked_mul(self.height as usize)?;
        let expected = pixels.checked_mul(self.samples)?;

        let mut data = Vec::with_capacity(expected);
        for (at, length) in &self.strips {
            let strip = bytes.get(*at..*at + *length)?;
            match self.compression {
                1 => data.extend_from_slice(strip),
                32773 => unpack_packbits(strip, &mut data)?,
                _ => return None,
            }
        }
        if data.len() < expected {
            return None;
        }

        let mut picture = image::RgbaImage::new(self.width, self.height);
        let frame = picture.as_mut();

        for index in 0..pixels {
            let at = index * self.samples;
            // ColorMap runs are channel-major: R at 0, G at +256, B at +512.
            let entry = data[at] as usize;
            let (mut red, mut green, mut blue) = (
                self.table[entry],
                self.table[256 + entry],
                self.table[512 + entry],
            );
            let alpha = if self.samples > 1 { data[at + 1] } else { 255 };

            // Associated alpha is premultiplied: un-premultiply via `back_out`, with alpha == 0
            // forced to RGB 0 instead of dividing by zero.
            if self.associated && alpha != 255 {
                if alpha == 0 {
                    red = 0;
                    green = 0;
                    blue = 0;
                } else {
                    red = back_out(red, alpha);
                    green = back_out(green, alpha);
                    blue = back_out(blue, alpha);
                }
            }

            frame[index * 4] = red;
            frame[index * 4 + 1] = green;
            frame[index * 4 + 2] = blue;
            frame[index * 4 + 3] = alpha;
        }

        Some(picture)
    }
}

/// Un-premultiply one 8-bit colour channel: `min(255, colour * 255 / alpha)`.
/// CONTRACT: `alpha != 0` (`picture` handles alpha == 0 before calling).
fn back_out(colour: u8, alpha: u8) -> u8 {
    (colour as u32 * 255 / alpha as u32).min(255) as u8
}

/// PackBits-decode one TIFF strip into `out` (compression 32773).
/// CONTRACT: signed count byte: `0..=127` copies `count + 1` literal bytes; `-127..=-1` repeats the
/// next byte `1 - count` times; `-128` is a no-op. Applied over the whole strip, not per row.
/// `None` if a run is truncated.
fn unpack_packbits(packed: &[u8], out: &mut Vec<u8>) -> Option<()> {
    let mut at = 0;
    while at < packed.len() {
        let count = packed[at] as i8;
        at += 1;

        if count >= 0 {
            let run = count as usize + 1;
            out.extend_from_slice(packed.get(at..at.checked_add(run)?)?);
            at += run;
        } else if count != -128 {
            let value = *packed.get(at)?;
            at += 1;
            out.resize(out.len() + (1 - count as i32) as usize, value);
        }
    }

    Some(())
}

fn hex(byte: u8) -> Option<u8> {
    match byte {
        b'0'..=b'9' => Some(byte - b'0'),
        b'a'..=b'f' => Some(byte - b'a' + 10),
        b'A'..=b'F' => Some(byte - b'A' + 10),
        _ => None,
    }
}

/// Byte offset of the first occurrence of `marker` in `bytes`.
fn find(bytes: &[u8], marker: &[u8]) -> Option<usize> {
    bytes
        .windows(marker.len())
        .position(|window| window == marker)
}

/// Raw preview payload, classified by kind.
enum Preview {
    /// WMF/EMF drawing records, replayed by GDI (`src/readers/metafile_image.rs`).
    Metafile(Vec<u8>),
    /// TIFF picture bytes, decoded by `image` or `Palette`.
    Picture(Vec<u8>),
}

/// Build the cache key from the file's current path, mtime and length (missing metadata ->
/// `None`/0).
fn dimension_key(path: &Path) -> DimensionKey {
    let metadata = std::fs::metadata(path).ok();

    DimensionKey {
        path: path.to_path_buf(),
        modified: metadata
            .as_ref()
            .and_then(|metadata| metadata.modified().ok()),
        len: metadata.map(|metadata| metadata.len()).unwrap_or(0),
    }
}

/// Insert a freshly probed size (including `None`) into `DIMENSIONS`; lock failure drops the write.
fn remember_dimensions(key: DimensionKey, dimensions: Option<(u32, u32)>) {
    if let Ok(mut cache) = DIMENSIONS.lock() {
        cache.insert(key, dimensions);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    fn temp_eps(name: &str, bytes: &[u8]) -> PathBuf {
        let dir = std::env::temp_dir().join("rhp-eps-tests");
        let _ = fs::create_dir_all(&dir);
        let path = dir.join(name);
        let mut f = File::create(&path).expect("create temp eps");
        f.write_all(bytes).expect("write temp eps");
        path
    }

    #[test]
    fn rejects_empty_garbage_and_out_of_bounds_container_offsets() {
        let garbage = temp_eps("garbage.eps", b"not an eps file at all");
        assert_eq!(dimensions(&garbage), None);
        assert_eq!(decode(&garbage, 64, 64), None);
        assert_eq!(decode(&garbage, 0, 64), None);

        // DOS EPS header with TIFF offset/length pointing past EOF must be rejected cleanly.
        let mut bad_container = vec![0u8; WINDOWS_HEADER];
        bad_container[..4].copy_from_slice(&WINDOWS_SIGNATURE);
        bad_container[20..24].copy_from_slice(&100u32.to_le_bytes()); // offset past EOF
        bad_container[24..28].copy_from_slice(&64u32.to_le_bytes());
        let bad_path = temp_eps("bad-offset.eps", &bad_container);
        assert_eq!(dimensions(&bad_path), None);
        assert_eq!(decode(&bad_path, 32, 32), None);

        // Overflowing offset + size must not panic.
        let mut overflow = vec![0u8; WINDOWS_HEADER];
        overflow[..4].copy_from_slice(&WINDOWS_SIGNATURE);
        overflow[20..24].copy_from_slice(&u32::MAX.to_le_bytes());
        overflow[24..28].copy_from_slice(&16u32.to_le_bytes());
        let overflow_path = temp_eps("overflow.eps", &overflow);
        assert_eq!(dimensions(&overflow_path), None);

        let _ = fs::remove_file(garbage);
        let _ = fs::remove_file(bad_path);
        let _ = fs::remove_file(overflow_path);
    }

    #[test]
    fn parses_hex_comment_preview_and_rejects_non_hex() {
        // Minimal malformed comment preview with non-hex terminates cleanly with None.
        let bad_comment = temp_eps(
            "bad-comment.eps",
            b"%!PS-Adobe-3.0 EPSF-3.0\n%%BeginPreview: 2 2 1 1\n%ZZZZ\n%%EndPreview\n",
        );
        assert_eq!(dimensions(&bad_comment), None);
        let _ = fs::remove_file(bad_comment);
    }

    #[test]
    fn clearing_the_dimensions_gives_the_held_programs_back() {
        let key = dimension_key(Path::new("cleared.eps"));
        DIMENSIONS
            .lock()
            .expect("eps dimensions")
            .insert(key.clone(), Some((90, 60)));
        assert!(DIMENSIONS
            .lock()
            .expect("eps dimensions")
            .get(&key)
            .is_some());

        clear_dimensions();

        assert!(
            DIMENSIONS
                .lock()
                .expect("eps dimensions")
                .get(&key)
                .is_none(),
            "the away flush gives the measured EPS sizes back"
        );
    }
}
