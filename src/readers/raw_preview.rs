//! Embedded preview of a camera raw, for files no codec or engine can develop.
//!
//! A raw holds sensor readings, but almost every camera also writes a finished picture (a
//! JPEG or an uncompressed RGB strip) for its screen and for Explorer's thumbnail. This
//! module finds that picture without demosaicing: it walks the TIFF-style IFD chain a raw
//! is built around (`tiff_preview`) and blind-scans the whole buffer for the largest JPEG
//! stream (`scan_jpeg`, for maker-specific containers like Leaf/Sigma/Minolta), then
//! decodes the largest candidate.
//!
//! ORDER: `preview` is the last resort in the picture chain — after the Windows codec, the
//! `image` crate readers and the ImageMagick engine (XREF:
//! `src/ui/preview_window/load.rs::load_static_image`,
//! `src/ui/preview_window/load_dispatch.rs::load_media` -> `load_raw_preview`).
//! EXCEPTION: `developed_preview` is asked FIRST in `load_static_image` for a linear-RGB
//! film-scanner raw (largest IFD photometric == 2 with >= 3 samples), which has no Bayer
//! mosaic; every mosaic raw returns `None` there.
//!
//! CONTRACT: all entry points first require `is_raw_extension` (name-only,
//! `src/formats/codecs.rs::is_raw_extension`). `read_all` takes the file whole only when
//! `1..=MAX_READ_BYTES` (64 MiB), else `None`; a bigger raw is left to the codec/engine.
//! `dimensions` stops after candidate selection (no pixel decode); `preview` and
//! `developed_preview` decode the winner.

use std::collections::HashSet;
use std::io::Read;
use std::path::Path;

/// Whole-file read cap, UNIT: bytes (64 MiB). A raw's preview can sit anywhere and its
/// strips are scattered, so the whole file is read; `read_all` rejects length 0 or > cap.
const MAX_READ_BYTES: u64 = 64 * 1024 * 1024;

/// Decode the largest embedded picture in raw `path`; `None` when the extension is not a raw
/// (`is_raw_extension`), the file is unreadable/empty/>`MAX_READ_BYTES`, or no candidate
/// decodes.
pub(crate) fn preview(path: &Path) -> Option<image::DynamicImage> {
    if !crate::formats::codecs::is_raw_extension(path) {
        return None;
    }

    let data = read_all(path)?;
    let best = best_picture(&data)?;
    decode(best.0, best.1, best.2, best.3)
}

/// Decode the embedded preview of a raw whose largest image is linear RGB rather than a
/// Bayer mosaic (film scanners); `None` for any other file or if the preview will not
/// decode.
///
/// WHY: a scanner sees RGB at every position, so there is no Bayer pattern to demosaic and
/// a raw developer would instead guess the tonal curve of a linear image. The embedded
/// preview already has that curve applied and is the picture the thumbnail shows, so this
/// shape skips codec/engine development (`load_static_image` asks it first); every mosaic
/// raw -> `None` here.
pub(crate) fn developed_preview(path: &Path) -> Option<image::DynamicImage> {
    if !crate::formats::codecs::is_raw_extension(path) {
        return None;
    }

    let data = read_all(path)?;
    // UNIT: TIFF photometric 2 = RGB, SamplesPerPixel >= 3 = scanner-like linear RGB; a
    // mosaic raw reporting the RGB photometric (some ORFs do) has 1 sample and fails here.
    let (photometric, samples) = largest_shape(&data)?;
    if photometric != 2 || samples < 3 {
        return None;
    }
    let best = best_picture(&data)?;
    decode(best.0, best.1, best.2, best.3)
}

/// Stored size `(width, height)` of the largest embedded picture, no pixel decode.
/// Used by `src/ui/preview_window/pixels.rs::image_dimensions_with_header_check` for raws
/// after `codec_dimensions`, so the layout uses the largest picture rather than the first
/// IFD's thumbnail.
pub(crate) fn dimensions(path: &Path) -> Option<(u32, u32)> {
    if !crate::formats::codecs::is_raw_extension(path) {
        return None;
    }

    let data = read_all(path)?;
    let best = best_picture(&data)?;
    Some((best.1, best.2))
}

/// Read the whole file when its length is `1..=MAX_READ_BYTES`; else `None`.
fn read_all(path: &Path) -> Option<Vec<u8>> {
    let mut file = std::fs::File::open(path).ok()?;
    let length = file.metadata().ok()?.len();
    if length == 0 || length > MAX_READ_BYTES {
        return None;
    }
    let mut data = vec![0u8; length as usize];
    file.read_exact(&mut data).ok()?;
    Some(data)
}

/// Largest embedded-picture candidate over the whole buffer: `(bytes, width, height, jpeg)`.
/// GOTCHA: `tiff_preview` already merges IFD candidates with `scan_jpeg` unless IFD0 is
/// JPEG-compressed (`raw_is_jpeg`); this function scans JPEG unconditionally again and
/// picks the larger area, directory winning ties (`>=`). So non-JPEG raws scan twice and
/// raw-is-JPEG files still get the blind scan here.
fn best_picture(data: &[u8]) -> Option<(Vec<u8>, u32, u32, bool)> {
    let from_directory = tiff_preview(data);
    let scan = scan_jpeg(data).map(|(bytes, width, height)| (bytes, width, height, true));
    match (from_directory, scan) {
        (Some(directory), Some(scan)) => {
            if pixels(directory.1, directory.2) >= pixels(scan.1, scan.2) {
                Some(directory)
            } else {
                Some(scan)
            }
        }
        (Some(directory), None) => Some(directory),
        (None, Some(scan)) => Some(scan),
        (None, None) => None,
    }
}

/// `(photometric, samples)` of the largest IFD (by pixel area) in a TIFF-shaped file,
/// including SubIFDs (`0x014A`); the largest image says what the raw actually is, not a
/// thumbnail.
/// CONTRACT: starts at IFD0, follows next-IFD links + SubIFDs, skips repeated/zero
/// offsets, walks at most 32 distinct IFDs (`seen.len() > 32`), keeps the first on equal
/// area (`>`); any malformed tag read (`?`) -> `None` for the whole file.
fn largest_shape(data: &[u8]) -> Option<(u32, u32)> {
    let tiff = Tiff::new(data)?;
    let mut pending = vec![tiff.first_ifd()?];
    let mut seen = HashSet::new();
    let mut best: Option<(u64, (u32, u32))> = None;

    while let Some(ifd) = pending.pop() {
        if ifd == 0 || !seen.insert(ifd) || seen.len() > 32 {
            continue;
        }
        let count = tiff.u16(ifd)?;
        let mut width = 0u32;
        let mut height = 0u32;
        let mut photometric = 0u32;
        let mut samples = 0u32;
        let mut sub_ifds: Vec<u32> = Vec::new();

        // Tags: 0x0100 width, 0x0101 height, 0x0106 photometric, 0x0115 samples,
        // 0x014A SubIFDs.
        for index in 0..count as usize {
            let at = ifd + 2 + index * 12;
            let tag = tiff.u16(at)?;
            let entry = tiff.entry(at)?;
            match tag {
                0x0100 => width = entry.first_u32(&tiff).unwrap_or(0),
                0x0101 => height = entry.first_u32(&tiff).unwrap_or(0),
                0x0106 => photometric = entry.first_u32(&tiff).unwrap_or(0),
                0x0115 => samples = entry.first_u32(&tiff).unwrap_or(0),
                0x014A => sub_ifds = entry.values_u32(&tiff),
                _ => {}
            }
        }

        let area = pixels(width, height);
        if best.map(|(held, _)| area > held).unwrap_or(true) {
            best = Some((area, (photometric, samples)));
        }

        if let Some(next) = tiff.u32(ifd + 2 + count as usize * 12) {
            if next != 0 {
                pending.push(next as usize);
            }
        }
        for offset in sub_ifds {
            if offset != 0 {
                pending.push(offset as usize);
            }
        }
    }

    best.map(|(_, shape)| shape)
}

fn pixels(width: u32, height: u32) -> u64 {
    u64::from(width) * u64::from(height)
}

/// One embedded-picture candidate: bytes (JPEG stream or raw RGB8 samples), declared size,
/// and `jpeg` = true for JPEG / false for uncompressed RGB8.
struct Candidate {
    bytes: Vec<u8>,
    width: u32,
    height: u32,
    jpeg: bool,
}

/// Best embedded-picture candidate found by walking a TIFF-style raw's IFD chain from IFD0
/// (next-IFD links + SubIFDs `0x014A`; at most 32 distinct IFDs, zero/repeated offsets
/// skipped).
///
/// ORDER/CONTRACT: IFD0 is the sensor reading; `order > 0` or reduced-resolution bit 0
/// (`0x00FE & 1`) marks a preview candidate. Usable = JPEG (compression 6/7 or `FF D8`
/// header) or uncompressed RGB8 (`compression == 1`, photometric 2, samples >= 3, bits ==
/// 8); largest pixel area wins (strict `>`).
/// GOTCHA: when IFD0 compression == 7 (JPEG-compressed sensor data), this function skips
/// its own blind `scan_jpeg` and returns the directory best only — but `best_picture` still
/// scans afterwards. Otherwise the larger of directory/scan wins, scan winning ties (`>=`).
fn tiff_preview(data: &[u8]) -> Option<(Vec<u8>, u32, u32, bool)> {
    let tiff = Tiff::new(data)?;
    let mut pending = vec![tiff.first_ifd()?];
    let mut seen = HashSet::new();
    let mut order = 0usize;
    let mut best: Option<Candidate> = None;
    let mut raw_is_jpeg = false;

    while let Some(ifd) = pending.pop() {
        if ifd == 0 || !seen.insert(ifd) || seen.len() > 32 {
            continue;
        }
        let Some(count) = tiff.u16(ifd) else {
            continue;
        };
        let mut tags: std::collections::HashMap<u16, Entry> = std::collections::HashMap::new();
        for index in 0..count as usize {
            let entry_at = ifd + 2 + index * 12;
            let Some(tag) = tiff.u16(entry_at) else {
                break;
            };
            let Some(entry) = tiff.entry(entry_at) else {
                break;
            };
            tags.entry(tag).or_insert(entry);
        }

        let width = tags
            .get(&0x0100)
            .and_then(|entry| entry.first_u32(&tiff))
            .unwrap_or(0);
        let height = tags
            .get(&0x0101)
            .and_then(|entry| entry.first_u32(&tiff))
            .unwrap_or(0);
        let compression = tags
            .get(&0x0103)
            .and_then(|entry| entry.first_u32(&tiff))
            .unwrap_or(1);
        let photometric = tags
            .get(&0x0106)
            .and_then(|entry| entry.first_u32(&tiff))
            .unwrap_or(0);
        let samples = tags
            .get(&0x0115)
            .and_then(|entry| entry.first_u32(&tiff))
            .unwrap_or(1);
        let bits = tags
            .get(&0x0102)
            .and_then(|entry| entry.first_u32(&tiff))
            .unwrap_or(8);
        let reduced = tags
            .get(&0x00FE)
            .and_then(|entry| entry.first_u32(&tiff))
            .unwrap_or(0);

        // IFD0 compression 7 = JPEG-compressed sensor data; a JPEG in the file may then be
        // sensor data, so skip the blind JPEG scan below for this file (`raw_is_jpeg`).
        if order == 0 && compression == 7 {
            raw_is_jpeg = true;
        }

        // Preview = any IFD after IFD0, or one whose NewSubfileType (0x00FE) has the
        // reduced-resolution bit 0 set (camera JPEG previews carry it; thumbnails are
        // ordinary second directories).
        let is_preview = order > 0 || reduced & 1 != 0;

        if is_preview && width > 0 && height > 0 {
            let data_at = strip_or_tile_data(&tags, &tiff);
            if let Some(bytes) = data_at {
                let jpeg = compression == 6 || compression == 7 || bytes.starts_with(&[0xFF, 0xD8]);
                // Usable: JPEG (compression 6 old-style / 7, or a JFIF/Exif SOI magic), or
                // uncompressed RGB8 (`compression == 1`, photometric 2, >= 3 samples, 8
                // bits). Maker-specific compressed raw data is rejected.
                let usable = if jpeg {
                    true
                } else {
                    compression == 1 && photometric == 2 && samples >= 3 && bits == 8
                };
                if usable && !bytes.is_empty() {
                    let candidate = Candidate {
                        bytes,
                        width,
                        height,
                        jpeg,
                    };
                    if best
                        .as_ref()
                        .map(|held| {
                            pixels(candidate.width, candidate.height)
                                > pixels(held.width, held.height)
                        })
                        .unwrap_or(true)
                    {
                        best = Some(candidate);
                    }
                }
            }
        }

        // Chain: next IFD offset (after the entry table), then every SubIFD (0x014A).
        if let Some(next) = tiff.u32(ifd + 2 + count as usize * 12) {
            if next != 0 {
                pending.push(next as usize);
            }
        }
        if let Some(entry) = tags.get(&0x014A) {
            for offset in entry.values_u32(&tiff) {
                if offset != 0 {
                    pending.push(offset as usize);
                }
            }
        }
        order += 1;
    }

    if raw_is_jpeg {
        return best.map(|candidate| {
            (
                candidate.bytes,
                candidate.width,
                candidate.height,
                candidate.jpeg,
            )
        });
    }

    // A full-size JPEG may sit in the file unreferenced by any IFD while the directory
    // preview is a small thumbnail; take the larger (scan wins ties by `>=`).
    let scanned = scan_jpeg(data);
    let best = match (best, scanned) {
        (Some(directory), Some(scan)) => {
            if pixels(scan.1, scan.2) >= pixels(directory.width, directory.height) {
                Some(Candidate {
                    bytes: scan.0,
                    width: scan.1,
                    height: scan.2,
                    jpeg: true,
                })
            } else {
                Some(directory)
            }
        }
        (Some(directory), None) => Some(directory),
        (None, Some(scan)) => Some(Candidate {
            bytes: scan.0,
            width: scan.1,
            height: scan.2,
            jpeg: true,
        }),
        (None, None) => None,
    }?;

    Some((best.bytes, best.width, best.height, best.jpeg))
}

/// Concatenate one IFD's strips (`0x0111` offsets / `0x0117` byte counts) or tiles
/// (`0x0144` / `0x0145`), strips tried before tiles.
/// CONTRACT: offsets and counts must exist, be non-empty and have equal length; every slice
/// must lie inside the buffer (`Tiff::slice`); otherwise `None` (falls through to tiles,
/// then no candidate).
fn strip_or_tile_data(
    tags: &std::collections::HashMap<u16, Entry>,
    tiff: &Tiff<'_>,
) -> Option<Vec<u8>> {
    for (offsets, counts) in [(0x0111u16, 0x0117u16), (0x0144, 0x0145)] {
        let Some(offset_entry) = tags.get(&offsets) else {
            continue;
        };
        let Some(count_entry) = tags.get(&counts) else {
            continue;
        };
        let offsets = offset_entry.values_u32(tiff);
        let counts = count_entry.values_u32(tiff);
        if offsets.is_empty() || offsets.len() != counts.len() {
            continue;
        }
        let mut out = Vec::new();
        let mut whole = true;
        for (offset, count) in offsets.into_iter().zip(counts) {
            match tiff.slice(offset as usize, count as usize) {
                Some(bytes) => out.extend_from_slice(bytes),
                None => {
                    whole = false;
                    break;
                }
            }
        }
        if whole && !out.is_empty() {
            return Some(out);
        }
    }
    None
}

/// Largest JPEG stream in `data` (by frame-header pixel area), with its declared
/// `(width, height)`.
/// Blind scan for `FF D8 FF` for containers this reader does not know: maker-specific
/// raws (Leaf, Sigma, Minolta) still write an ordinary JPEG for their screen, which is the
/// one thing they agree on.
/// ORDER: `jpeg_end` must find a whole stream; a false start advances `at = start + 3`, a
/// parsed stream advances to its end; `jpeg_size` must report a nonzero frame; larger area
/// wins, first wins ties (strict `>`). `None` if no valid stream.
fn scan_jpeg(data: &[u8]) -> Option<(Vec<u8>, u32, u32)> {
    let mut best: Option<(Vec<u8>, u32, u32)> = None;
    let mut at = 0usize;

    while let Some(start) = data
        .get(at..)
        .and_then(|rest| {
            rest.windows(3)
                .position(|window| window == [0xFF, 0xD8, 0xFF])
        })
        .map(|found| found + at)
    {
        // A start marker without a complete stream is a false positive in other data:
        // skip 3 bytes rather than giving up on the file.
        let Some(end) = jpeg_end(data, start) else {
            at = start + 3;
            continue;
        };
        let stream = &data[start..end];
        if let Some((width, height)) = jpeg_size(stream) {
            let better = best
                .as_ref()
                .map(|(_, w, h)| pixels(width, height) > pixels(*w, *h))
                .unwrap_or(true);
            if better {
                best = Some((stream.to_vec(), width, height));
            }
        }
        at = end;
    }

    best
}

/// End offset (exclusive) of the JPEG stream starting at `start` (`FF D8`), walking segment
/// lengths rather than searching for `FF D9` (which can occur inside entropy data).
/// GOTCHA: SOS (`0xDA`) skips its header then scans entropy data for `FF` not followed by
/// `0x00` (stuffed) or `0xD0..=0xD7` (restart); `FF D9` ends the stream, another marker
/// resumes segment walking; standalone markers (`0x01`, `0xD0..=0xD7`) carry no length.
fn jpeg_end(data: &[u8], start: usize) -> Option<usize> {
    let mut at = start + 2;
    loop {
        if at + 2 > data.len() || data[at] != 0xFF {
            return None;
        }
        let marker = data[at + 1];
        if marker == 0xD9 {
            return Some(at + 2);
        }
        if at + 4 > data.len() {
            return None;
        }
        // SOS: entropy data runs to the next marker that is not a stuffed 0x00 or a
        // restart marker (0xD0..=0xD7).
        if marker == 0xDA {
            let length = u16::from_be_bytes([data[at + 2], data[at + 3]]) as usize;
            let mut scan = at + 2 + length;
            while scan + 1 < data.len() {
                if data[scan] == 0xFF {
                    let next = data[scan + 1];
                    if next != 0x00 && !(0xD0..=0xD7).contains(&next) {
                        if next == 0xD9 {
                            return Some(scan + 2);
                        }
                        // Next segment (another scan or a table) starts here.
                        at = scan;
                        break;
                    }
                    scan += 2;
                } else {
                    scan += 1;
                }
            }
            if scan + 1 >= data.len() {
                return None;
            }
            continue;
        }
        if marker == 0x01 || (0xD0..=0xD7).contains(&marker) {
            at += 2;
            continue;
        }
        let length = u16::from_be_bytes([data[at + 2], data[at + 3]]) as usize;
        if length < 2 {
            return None;
        }
        at += 2 + length;
    }
}

/// `(width, height)` declared by the first SOF marker (`0xC0..=0xCF` excluding DHT `0xC4`,
/// JPG `0xC8`, DAC `0xCC`); walks segment lengths from offset 2 (expects a stream starting
/// `FF D8`). Zero dimension or malformed segment -> `None`.
fn jpeg_size(data: &[u8]) -> Option<(u32, u32)> {
    let mut at = 2usize;
    while at + 9 < data.len() {
        if data[at] != 0xFF {
            return None;
        }
        let marker = data[at + 1];
        if (0xC0..=0xCF).contains(&marker) && marker != 0xC4 && marker != 0xC8 && marker != 0xCC {
            let height = u16::from_be_bytes([data[at + 5], data[at + 6]]) as u32;
            let width = u16::from_be_bytes([data[at + 7], data[at + 8]]) as u32;
            return (width > 0 && height > 0).then_some((width, height));
        }
        if marker == 0xD8 || marker == 0xD9 || marker == 0x01 || (0xD0..=0xD7).contains(&marker) {
            at += 2;
            continue;
        }
        let length = u16::from_be_bytes([data[at + 2], data[at + 3]]) as usize;
        if length < 2 {
            return None;
        }
        at += 2 + length;
    }
    None
}

/// Decode one candidate into a `DynamicImage`.
/// GOTCHA: the JPEG branch ignores `width`/`height` and decodes from the stream
/// (`image::load_from_memory`); the RGB8 strip branch requires `bytes.len() >= width *
/// height * 3` and takes the first `width * height * 3` bytes.
fn decode(bytes: Vec<u8>, width: u32, height: u32, jpeg: bool) -> Option<image::DynamicImage> {
    if jpeg {
        return image::load_from_memory(&bytes).ok();
    }

    // An uncompressed RGB strip, eight bits a sample.
    let expected = width as usize * height as usize * 3;
    if bytes.len() < expected {
        return None;
    }
    let rgb = image::RgbImage::from_raw(width, height, bytes[..expected].to_vec())?;
    Some(image::DynamicImage::ImageRgb8(rgb))
}

/// TIFF-style directory reader over one byte buffer; byte order from the `II`/`MM` magic.
struct Tiff<'a> {
    data: &'a [u8],
    little: bool,
}

struct Entry {
    kind: u16,
    count: u32,
    /// Absolute offset/position of the first value element (entry + 8 when inline).
    value_at: usize,
}

impl<'a> Tiff<'a> {
    fn new(data: &'a [u8]) -> Option<Self> {
        let little = match data.get(0..2)? {
            b"II" => true,
            b"MM" => false,
            _ => return None,
        };
        Some(Self { data, little })
    }

    /// IFD0 offset from bytes 4..8 when the u16 at byte 2 is TIFF magic 42 or an ORF-style
    /// variant (`0x4F52`/`0x5352`, `IIRO`/`MMOR`/`IIRS`; `0x4352` also accepted; see
    /// `src/formats/metadata.rs` TIFF magic check); else `None`.
    fn first_ifd(&self) -> Option<usize> {
        let magic = self.u16(2)?;
        match magic {
            42 | 0x4F52 | 0x4352 | 0x5352 => self.u32(4).map(|offset| offset as usize),
            _ => None,
        }
    }

    fn u16(&self, at: usize) -> Option<u16> {
        let bytes = self.data.get(at..at + 2)?;
        Some(if self.little {
            u16::from_le_bytes([bytes[0], bytes[1]])
        } else {
            u16::from_be_bytes([bytes[0], bytes[1]])
        })
    }

    fn u32(&self, at: usize) -> Option<u32> {
        let bytes = self.data.get(at..at + 4)?;
        Some(if self.little {
            u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])
        } else {
            u32::from_be_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])
        })
    }

    fn slice(&self, at: usize, length: usize) -> Option<&'a [u8]> {
        self.data.get(at..at.checked_add(length)?)
    }

    /// Decode the 12-byte IFD entry at `at`: kind (u16 at +2), count (u32 at +4); value is
    /// inline at +8 when `type_size(kind) * count <= 4`, else an absolute u32 offset at +8.
    /// Overflow/malformed -> `None`.
    fn entry(&self, at: usize) -> Option<Entry> {
        let kind = self.u16(at + 2)?;
        let count = self.u32(at + 4)?;
        let size = type_size(kind).checked_mul(count as usize)?;
        let value_at = if size <= 4 {
            at + 8
        } else {
            self.u32(at + 8)? as usize
        };
        Some(Entry {
            kind,
            count,
            value_at,
        })
    }
}

impl Entry {
    fn first_u32(&self, tiff: &Tiff<'_>) -> Option<u32> {
        self.values_u32(tiff).into_iter().next()
    }

    /// Values for kind 3 (SHORT, u16) or 4 (LONG, u32); any other kind -> empty `Vec`.
    fn values_u32(&self, tiff: &Tiff<'_>) -> Vec<u32> {
        match self.kind {
            3 => (0..self.count as usize)
                .filter_map(|index| tiff.u16(self.value_at + index * 2).map(u32::from))
                .collect(),
            4 => (0..self.count as usize)
                .filter_map(|index| tiff.u32(self.value_at + index * 4))
                .collect(),
            _ => Vec::new(),
        }
    }
}

/// Byte width of TIFF type codes: 1/2/6/7 -> 1, 3/8 -> 2, 4/9/11 -> 4, 5/10/12 -> 8,
/// unknown -> 1.
fn type_size(kind: u16) -> usize {
    match kind {
        1 | 2 | 6 | 7 => 1,
        3 | 8 => 2,
        4 | 9 | 11 => 4,
        5 | 10 | 12 => 8,
        _ => 1,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_jpeg_is_found_and_measured() {
        // Synthetic SOF0 JPEG: 320x200 frame header then EOI.
        let mut jpeg = vec![0xFF, 0xD8];
        jpeg.extend_from_slice(&[0xFF, 0xC0, 0x00, 0x11, 0x08]);
        jpeg.extend_from_slice(&200u16.to_be_bytes());
        jpeg.extend_from_slice(&320u16.to_be_bytes());
        jpeg.extend_from_slice(&[0x03, 0x01, 0x11, 0x00, 0x02, 0x11, 0x01, 0x03, 0x11, 0x01]);
        jpeg.extend_from_slice(&[0xFF, 0xD9]);

        assert_eq!(jpeg_size(&jpeg), Some((320, 200)));
        assert_eq!(jpeg_end(&jpeg, 0), Some(jpeg.len()));

        let mut wrapped = vec![0u8; 100];
        wrapped.extend_from_slice(&jpeg);
        wrapped.extend_from_slice(&[0u8; 20]);
        let (stream, width, height) = scan_jpeg(&wrapped).expect("the stream was found");
        assert_eq!((width, height), (320, 200));
        assert_eq!(stream, jpeg);
    }

    /// Synthetic little-endian TIFF: IFD0 (Orientation only) links to IFD1, a 4x3 8-bit RGB
    /// preview in one strip.
    fn a_tiff_with_a_preview() -> Vec<u8> {
        // IFD0: one entry and a pointer to IFD1. IFD1: a 4x3, 8-bit RGB preview in one strip.
        let samples = [1u8, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];
        let ifd1 = 8 + 2 + 12 + 4;
        let ifd1_size = 2 + 8 * 12 + 4;
        let strip_at = ifd1 + ifd1_size;
        let bits_at = strip_at + samples.len();

        let mut data = Vec::new();
        data.extend_from_slice(b"II");
        data.extend_from_slice(&42u16.to_le_bytes());
        data.extend_from_slice(&8u32.to_le_bytes());

        // IFD0
        data.extend_from_slice(&1u16.to_le_bytes());
        data.extend_from_slice(&0x0112u16.to_le_bytes()); // Orientation
        data.extend_from_slice(&3u16.to_le_bytes());
        data.extend_from_slice(&1u32.to_le_bytes());
        data.extend_from_slice(&[1, 0, 0, 0]);
        data.extend_from_slice(&(ifd1 as u32).to_le_bytes());

        // IFD1
        data.extend_from_slice(&8u16.to_le_bytes());
        for (tag, kind, count, value) in [
            (0x0100u16, 4u16, 1u32, 4u32),
            (0x0101, 4, 1, 3),
            (0x0102, 3, 3, bits_at as u32),
            (0x0103, 3, 1, 1),
            (0x0106, 3, 1, 2),
            (0x0111, 4, 1, strip_at as u32),
            (0x0115, 3, 1, 3),
            (0x0117, 4, 1, samples.len() as u32),
        ] {
            data.extend_from_slice(&tag.to_le_bytes());
            data.extend_from_slice(&kind.to_le_bytes());
            data.extend_from_slice(&count.to_le_bytes());
            data.extend_from_slice(&value.to_le_bytes());
        }
        data.extend_from_slice(&0u32.to_le_bytes()); // no IFD after this one
        data.extend_from_slice(&samples);
        data.extend_from_slice(&[8, 0, 8, 0, 8, 0]); // bits per sample

        data
    }

    #[test]
    fn a_tiff_directory_names_its_preview() {
        let data = a_tiff_with_a_preview();

        let (bytes, width, height, jpeg) = tiff_preview(&data).expect("a preview");
        assert_eq!((width, height, jpeg), (4, 3, false));
        assert_eq!(bytes, [1u8, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
    }

    /// `dimensions` reports the largest preview (IFD1 4x3), not IFD0; a non-raw extension
    /// returns None.
    #[test]
    fn a_raws_size_is_its_largest_picture() {
        let folder = std::env::temp_dir().join("rust-hover-preview-raw-size");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let path = folder.join("probe.cr2");
        std::fs::write(&path, a_tiff_with_a_preview()).expect("a written raw");

        assert_eq!(dimensions(&path), Some((4, 3)));
        assert_eq!(
            dimensions(&folder.join("probe.txt")),
            None,
            "only a raw is read"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }
}
