//! The picture a camera raw keeps of itself, for the files nothing else can develop.
//!
//! A raw is sensor readings, but almost every camera also writes a finished picture beside
//! them - a JPEG, or an RGB strip - for the camera's own screen and for the thumbnail a file
//! manager shows. This module finds that picture without developing anything: it walks the
//! TIFF-style directory a raw is built around, or scans the file for a JPEG stream where the
//! container is a maker's own (Leaf, Sigma, Minolta), and hands back the largest preview it
//! can decode.
//!
//! It is the last resort, not the first: the codec Windows has develops a raw properly, and
//! the installed ImageMagick develops the ones it does not, both with demosaicing, white
//! balance and the camera's own colour matrix. A preview is already developed, but at the
//! camera's own quality and size - which is exactly what Explorer shows - so it is what is
//! left when neither engine will draw the file at all.
//!
//! The read is bounded: a file up to [`MAX_READ_BYTES`] is taken whole, because a preview may
//! sit anywhere in it and its strips are scattered; a larger file is not read at all. The
//! samples this was written for are all far under it, and a raw larger than that has a codec
//! on this machine or is not going to be previewed by a scan of its bytes anyway.

use std::collections::HashSet;
use std::io::Read;
use std::path::Path;

/// How much of a file this reader will take. A camera raw's own preview is somewhere inside
/// it, and the directory that points at it can be anywhere as well, so the whole file is the
/// only window that needs no second guess.
const MAX_READ_BYTES: u64 = 64 * 1024 * 1024;

/// The largest embedded picture of `path`, decoded, or `None` where the file holds none this
/// reader can find.
pub(crate) fn preview(path: &Path) -> Option<image::DynamicImage> {
    if !crate::formats::codecs::is_raw_extension(path) {
        return None;
    }

    let data = read_all(path)?;
    let best = best_picture(&data)?;
    decode(best.0, best.1, best.2, best.3)
}

/// The camera's own rendering of a raw that has no demosaic to do: a file whose largest
/// image is plain RGB rather than a colour-filter mosaic, which is what a film scanner
/// writes.
///
/// A scanner has no Bayer pattern - its sensor sees red, green and blue at every position -
/// so there is nothing for a raw developer to demosaic, and what it would do instead is
/// guess at the tonal curve of a linear image. The camera's embedded preview is that curve
/// already applied, and it is the picture the file's own thumbnail shows. So for this one
/// shape the preview is preferred to a development, and for every mosaic raw it is not.
pub(crate) fn developed_preview(path: &Path) -> Option<image::DynamicImage> {
    if !crate::formats::codecs::is_raw_extension(path) {
        return None;
    }

    let data = read_all(path)?;
    // Plain RGB with three or more samples: a scanner's linear picture. A mosaic raw that
    // reports the RGB photometric (some ORFs do) is one sample deep and is not this.
    let (photometric, samples) = largest_shape(&data)?;
    if photometric != 2 || samples < 3 {
        return None;
    }
    let best = best_picture(&data)?;
    decode(best.0, best.1, best.2, best.3)
}

/// The size of the largest embedded picture, without decoding it.
///
/// It is what a layout places a raw at when no codec is installed to report the frame it
/// develops: the thumbnail in the file's first directory is often not the largest picture
/// the file keeps, and placing a hover by it is a preview the size of a thumbnail.
pub(crate) fn dimensions(path: &Path) -> Option<(u32, u32)> {
    if !crate::formats::codecs::is_raw_extension(path) {
        return None;
    }

    let data = read_all(path)?;
    let best = best_picture(&data)?;
    Some((best.1, best.2))
}

/// The whole file, where it is one this reader takes at all.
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

/// The largest embedded picture in the bytes, as its stream, size and whether it is a JPEG.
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

/// The photometric interpretation of the largest image in a TIFF-shaped file, which is the
/// one that says what the file actually is rather than what a thumbnail of it is.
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

/// One candidate: its bytes, its size, and whether those bytes are a JPEG or raw RGB samples.
struct Candidate {
    bytes: Vec<u8>,
    width: u32,
    height: u32,
    jpeg: bool,
}

/// The best embedded picture in a TIFF-shaped raw's directory.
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

        // The first directory is the sensor reading. If it is a JPEG-compressed one, every
        // JPEG in the file could be sensor data rather than a picture, so the blind scan
        // below is not trusted for this file.
        if order == 0 && compression == 7 {
            raw_is_jpeg = true;
        }

        // What a preview is: any directory after the first, or one the file itself marks as
        // a reduced-resolution image. The camera's JPEG previews carry that mark, and the
        // thumbnails are ordinary second directories.
        let is_preview = order > 0 || reduced & 1 != 0;

        if is_preview && width > 0 && height > 0 {
            let data_at = strip_or_tile_data(&tags, &tiff);
            if let Some(bytes) = data_at {
                let jpeg = compression == 6 || compression == 7 || bytes.starts_with(&[0xFF, 0xD8]);
                // A JPEG preview, or an uncompressed RGB one. Anything else (a compressed
                // raw with a maker's own scheme) is not a picture this reader can decode.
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

        // The next directory in the chain and every SubIFD of this one.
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

    // A directory preview may be a small thumbnail while a full-size JPEG sits in the file
    // unreferenced by it. The larger of the two is the picture the camera left.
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

/// The concatenated strip or tile data of one directory.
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

/// The largest JPEG stream in the bytes, with the size its frame header declares.
///
/// It is a scan rather than a parse of a container this reader does not know: a maker's own
/// directory (Leaf, Sigma, Minolta) still writes an ordinary JPEG for its screen, and the
/// stream it writes is the one thing every one of them agrees about.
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
        // A start marker that does not lead to a whole stream is a false one inside
        // some other data: step past it rather than giving up on the file.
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

/// Where the JPEG stream that begins at `start` ends, by walking its segments to the end of
/// the entropy-coded data rather than by looking for the next `FF D9` (which could be inside
/// it).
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
        // Start of scan: the compressed data runs to the next marker that is not a stuffed
        // byte or a restart marker.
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
                        // The next segment (another scan, or a table) starts here.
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

/// The picture size a JPEG's frame header declares.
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

/// Decode a candidate into a picture.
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

/// A TIFF directory reader over one buffer.
struct Tiff<'a> {
    data: &'a [u8],
    little: bool,
}

struct Entry {
    kind: u16,
    count: u32,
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
        // A tiny JPEG header with a frame of 320x200, then the end of image.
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

    /// A TIFF whose first directory is the reading and whose second is a 4x3, 8-bit RGB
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

    /// The size a raw is placed at is its largest picture's, not the thumbnail a first
    /// directory often names: a layout placed from the thumbnail draws the whole raw the
    /// size of a thumbnail.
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
