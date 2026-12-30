//! Photoshop documents (`.psd` / `.psb`), read for the merged picture in the file's last
//! section without parsing layers.
//!
//! The format ends with the flattened composite ("merged image") as Photoshop shows it.
//! `decode` steps over the colour mode, image resources and layer/mask sections by their
//! declared lengths, then reads the planar merged picture; layers, masks, blend modes and
//! effects are never parsed or composited.
//!
//! INVARIANT: no full-size document is held. `Reducer` box-averages each channel straight
//! into the `width` × `height` preview box, one source row at a time (plus, for RLE, the
//! per-row `counts` table bounded by `decode_budget_bytes()`). Channels are averaged
//! independently with no alpha premultiplication (straight alpha), matching
//! `src/ui/preview_window/picture_resize.rs::resample_triangle`.
//!
//! CONTRACT: no merged picture (`Maximize Compatibility` off) -> `None`; same for
//! unsupported colour modes (Multichannel, Lab, unknown), bad header, unsupported
//! depth/compression, or a row past the budget. A file this app has no reader for shows
//! nothing.

use crate::config::config::{decode_budget_bytes, frame_bytes_within_budget};
use flate2::read::ZlibDecoder;
use std::fs::File;
use std::io::{BufReader, Read, Seek, SeekFrom};
use std::path::Path;

/// File signature at bytes `0..4`.
const SIGNATURE: &[u8; 4] = b"8BPS";
/// Header length in bytes: signature (4), version (2), reserved (6), channels (2),
/// height (4), width (4), depth (2), colour mode (2); integers are big-endian.
const HEADER_BYTES: usize = 26;
/// Photoshop's ceiling on `header.channels` (56); bounds the RLE row-count table before
/// the budget check.
const MAX_CHANNELS: u16 = 56;
/// Largest side accepted for either version: PSB's 300,000 (PSD's own ceiling is
/// 30,000, but `header_from` applies this single bound to both).
const MAX_DIMENSION: u32 = 300_000;

/// `true` when `path`'s extension is `.psd` or `.psb` (ASCII case-insensitive); name
/// only, no read.
pub fn is_psd_file(path: &Path) -> bool {
    path.extension()
        .and_then(|ext| ext.to_str())
        .map(|ext| ext.eq_ignore_ascii_case("psd") || ext.eq_ignore_ascii_case("psb"))
        .unwrap_or(false)
}

/// Document size `(width, height)` from the 26-byte header alone.
/// Validates the same header + colour-mode gate as `decode` (`header_from` + `colour_of`);
/// `decode` additionally rejects unsupported depth/compression, a row past the budget, or
/// missing/undecodable merged data, so `Some` here does not guarantee `decode` succeeds.
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    let header = read_header(path)?;
    colour_of(header.color_mode)?;

    Some((header.width, header.height))
}

/// Merged picture `path` holds, box-averaged into `width` × `height` BGRA, top-down,
/// 4 bytes/pixel.
/// CONTRACT: `width == 0 || height == 0` -> `None`; target frame must pass
/// `frame_bytes_within_budget(width, height, 4)`; source row and RLE row-count table must
/// each fit `decode_budget_bytes()`; missing/undecodable merged data -> `None`.
pub fn decode(path: &Path, width: u32, height: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 {
        return None;
    }

    // The one canvas this reader allocates: the document's own picture is never held
    // whole, so the budget is asked of the preview rather than of the file.
    frame_bytes_within_budget(width, height, 4)?;

    let mut file = BufReader::new(File::open(path).ok()?);
    let mut header_bytes = [0u8; HEADER_BYTES];
    file.read_exact(&mut header_bytes).ok()?;
    let header = header_from(&header_bytes)?;
    let colour = colour_of(header.color_mode)?;

    // Colour mode section: palette for `Colour::Indexed` (`read_palette`), else skipped
    // by its declared length.
    let section = read_length(&mut file, 4)?;
    let palette = match colour {
        Colour::Indexed => Some(read_palette(&mut file, section)?),
        _ => {
            seek_over(&mut file, section)?;
            None
        }
    };

    // Image resources (colour profile, thumbnail, writer name) then layer/mask info
    // (layers, masks, blend modes, effects) are stepped over by their declared lengths,
    // never parsed; layer section length is 4 bytes in PSD, 8 in PSB (`header.large`).
    let resources = read_length(&mut file, 4)?;
    seek_over(&mut file, resources)?;
    let layers = read_length(&mut file, if header.large { 8 } else { 4 })?;
    seek_over(&mut file, layers)?;

    let compression = compression_of(read_u16(&mut file)?)?;

    let bytes_per_sample = match header.depth {
        1 | 8 => 1,
        16 => 2,
        32 => 4,
        _ => return None,
    };
    // UNIT: depth 1 packs 1 bit/pixel MSB-first -> `width.div_ceil(8)` row bytes; every
    // other depth stores `width * bytes_per_sample` (1 for 8-bit, 2 for 16-bit, 4 for 32).
    let row_bytes = if header.depth == 1 {
        header.width.div_ceil(8) as usize
    } else {
        header.width as usize * bytes_per_sample
    };

    // A source row is read whole into memory, so a row past `decode_budget_bytes()` (or
    // zero width) is refused here.
    if row_bytes == 0 || row_bytes as u64 > decode_budget_bytes() {
        return None;
    }

    let shape = Shape {
        width: header.width,
        height: header.height,
        depth: header.depth,
        row_bytes,
    };

    // RLE: per-row packed lengths for all `header.channels * height` rows (channel-major)
    // sit ahead of the data; read whole (`read_counts`, budget-checked) and walked in
    // step with the rows.
    let counts = match compression {
        Compression::Rle => read_counts(&mut file, header.channels, header.height, header.large)?,
        _ => Vec::new(),
    };

    // ZIP: one zlib stream over every channel's rows in order; reopen the file at the
    // current offset (`stream_position` accounts for `file`'s read buffer) and read rows
    // sequentially from the decoder, no row seeks.
    let stream = match compression {
        Compression::Zip { .. } => {
            let mut body = BufReader::new(File::open(path).ok()?);
            body.seek(SeekFrom::Start(file.stream_position().ok()?))
                .ok()?;
            Some(ZlibDecoder::new(body))
        }
        _ => None,
    };

    let mut picture = Picture {
        compression,
        counts,
        counts_index: 0,
        file,
        stream,
    };

    // Colour channels then optional alpha: the first channel past the colour ones is the
    // document's own transparency (PSD channel order); any further channel (spot colour,
    // extra mask) is not read. Extra channels' rows/counts remain in the file but are never
    // consumed, since wanted channels come first in channel-major order.
    let colour_channels = match colour {
        Colour::Rgb => 3,
        Colour::Cmyk => 4,
        _ => 1,
    };
    let has_alpha = header.channels as usize > colour_channels;
    let wanted = colour_channels + usize::from(has_alpha);

    let reducer = Reducer::new(shape.width, shape.height, width, height);
    let mut planes: Vec<Vec<u8>> = Vec::new();

    for channel in 0..wanted {
        let meaning = meaning_of(colour, channel, colour_channels, palette)?;
        let components = match meaning {
            Meaning::Palette(_) => 3,
            Meaning::Component => 1,
        };

        let reduced = reducer.reduce(&mut picture, &shape, &meaning, components)?;

        planes.extend(reduced);
    }

    compose(colour, has_alpha, &planes, width, height)
}

/// Parsed 26-byte PSD/PSB header (big-endian; offsets in `header_from`).
struct Header {
    /// Version 2 (PSB): 8-byte section lengths; version 1 (PSD): 4-byte.
    large: bool,
    /// Total channels including alpha/extra, `1..=MAX_CHANNELS`.
    channels: u16,
    width: u32,
    height: u32,
    /// Bits per sample; 1/8/16/32 only are accepted (`decode`).
    depth: u16,
    /// Photoshop colour mode code, decoded by `colour_of`.
    color_mode: u16,
}

/// Read and validate only the 26-byte header of `path`.
fn read_header(path: &Path) -> Option<Header> {
    let mut bytes = [0u8; HEADER_BYTES];
    File::open(path).ok()?.read_exact(&mut bytes).ok()?;

    header_from(&bytes)
}

/// Parse `bytes` as a header: `8BPS` signature, version 1/2, channels `1..=56`,
/// width/height `1..=300_000` (`MAX_DIMENSION` for both versions); anything else -> `None`.
fn header_from(bytes: &[u8]) -> Option<Header> {
    if bytes.len() < HEADER_BYTES || &bytes[0..4] != SIGNATURE {
        return None;
    }

    let large = match u16::from_be_bytes([bytes[4], bytes[5]]) {
        1 => false,
        2 => true,
        _ => return None,
    };

    let header = Header {
        large,
        channels: u16::from_be_bytes([bytes[12], bytes[13]]),
        height: u32::from_be_bytes([bytes[14], bytes[15], bytes[16], bytes[17]]),
        width: u32::from_be_bytes([bytes[18], bytes[19], bytes[20], bytes[21]]),
        depth: u16::from_be_bytes([bytes[22], bytes[23]]),
        color_mode: u16::from_be_bytes([bytes[24], bytes[25]]),
    };

    let sane = header.channels > 0
        && header.channels <= MAX_CHANNELS
        && header.width > 0
        && header.height > 0
        && header.width <= MAX_DIMENSION
        && header.height <= MAX_DIMENSION;

    sane.then_some(header)
}

/// Colour mode of the document, from the header's `color_mode` code.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Colour {
    /// Mode 0: 1 bit/pixel, 1 channel; bit set -> 255 (`row_samples`).
    Bitmap,
    /// Modes 1 (Grayscale) and 8 (Duotone): 1 grey channel; a duotone's curve is ignored
    /// and the underlying grey channel shown.
    Gray,
    /// Mode 2: 1 channel of indices into the palette in the colour mode section.
    Indexed,
    /// Mode 3: 3 channels (R, G, B) plus optional alpha.
    Rgb,
    /// Mode 4: 4 channels (C, M, Y, K) plus optional alpha.
    Cmyk,
}

/// Map PSD header colour-mode code -> `Colour`: 0/1/2/3/4/8 accepted; 7 (Multichannel),
/// 9 (Lab) and unknown codes -> `None` (no preview).
fn colour_of(mode: u16) -> Option<Colour> {
    match mode {
        0 => Some(Colour::Bitmap),
        1 | 8 => Some(Colour::Gray),
        2 => Some(Colour::Indexed),
        3 => Some(Colour::Rgb),
        4 => Some(Colour::Cmyk),
        // Multichannel and Lab: the first has no one picture to show, and the second
        // is not brought into screen values here.
        _ => None,
    }
}

/// How the merged picture's rows are packed (header compression code): `Raw` = code 0,
/// uncompressed rows.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Compression {
    Raw,
    /// Code 1: PackBits per row, with the per-row packed lengths in a separate table
    /// (`read_counts`) held up front.
    Rle,
    /// Codes 2/3: one zlib stream over every channel's rows in order (channel-major,
    /// scan-line order within each channel). `predicted` (code 3) stores each sample as
    /// the delta from the previous sample in the same row (`unwind_prediction`).
    Zip {
        predicted: bool,
    },
}

/// Map header compression code 0..=3 -> `Compression`; other codes -> `None`.
fn compression_of(value: u16) -> Option<Compression> {
    match value {
        0 => Some(Compression::Raw),
        1 => Some(Compression::Rle),
        2 => Some(Compression::Zip { predicted: false }),
        3 => Some(Compression::Zip { predicted: true }),
        _ => None,
    }
}

/// Source row geometry: `row_bytes` = `width.div_ceil(8)` for depth 1, else
/// `width * bytes_per_sample` (1 for 8-bit, 2 for 16-bit, 4 for 32-bit); pixels/bytes.
struct Shape {
    width: u32,
    height: u32,
    depth: u16,
    row_bytes: usize,
}

/// Sequential row reader over the merged picture: channel-major (every row of channel 0,
/// then channel 1, ...), one row per `next_row` call.
struct Picture {
    compression: Compression,
    /// RLE: packed length of every row of every channel, channel-major (`read_counts`);
    /// consumed in order by `counts_index` (only the first `wanted` channels are read).
    counts: Vec<u32>,
    counts_index: usize,
    file: BufReader<File>,
    /// ZIP: zlib stream positioned at the first row; `None` for Raw/RLE.
    stream: Option<ZlibDecoder<BufReader<File>>>,
}

impl Picture {
    /// Read and unpack the next row into `row`.
    /// CONTRACT: Raw reads `row_bytes`; RLE checks `count <= row_bytes + row_bytes / 128 + 2`
    /// before allocating `packed`; ZIP reads `row_bytes` from `stream` and unwinds prediction.
    /// Short/oversized/malformed data -> `None`.
    fn next_row(&mut self, shape: &Shape, row: &mut Vec<u8>) -> Option<()> {
        match self.compression {
            Compression::Raw => {
                row.clear();
                row.resize(shape.row_bytes, 0);
                self.file.read_exact(row).ok()?;
            }
            Compression::Rle => {
                let count = *self.counts.get(self.counts_index)? as usize;
                self.counts_index += 1;

                // PackBits worst-case packed length for `row_bytes` output: literal runs
                // of up to 128 bytes cost 1 header byte per 128 (`row_bytes / 128`) plus
                // one header byte; `+2` slack. Rejects a corrupt count before allocating.
                if count > shape.row_bytes + shape.row_bytes / 128 + 2 {
                    return None;
                }

                let mut packed = vec![0u8; count];
                self.file.read_exact(&mut packed).ok()?;
                unpack_row(&packed, row, shape.row_bytes)?;
            }
            Compression::Zip { predicted } => {
                row.clear();
                row.resize(shape.row_bytes, 0);
                self.stream.as_mut()?.read_exact(row).ok()?;

                if predicted {
                    unwind_prediction(row, shape)?;
                }
            }
        }

        Some(())
    }
}

/// Undo the row delta of `Compression::Zip { predicted: true }`.
/// 8-bit: byte prefix sum (`row[i] += row[i-1]`). 16-bit: big-endian u16 prefix sum over
/// samples (`wrapping_add`), carries stay inside the pair. 32-bit: rows are stored planar
/// (all byte 0 of every sample, then byte 1, ...); prefix-sum the stored byte stream, then
/// `gather_samples` interleaves the 4 bytes of each sample (big-endian f32 for
/// `row_samples`).
/// CONTRACT: depth 1 or other -> `None` (packed bits cannot carry a sample delta).
fn unwind_prediction(row: &mut [u8], shape: &Shape) -> Option<()> {
    match shape.depth {
        8 => {
            for at in 1..row.len() {
                row[at] = row[at].wrapping_add(row[at - 1]);
            }
        }
        16 => {
            for at in (2..row.len()).step_by(2) {
                let previous = u16::from_be_bytes([row[at - 2], row[at - 1]]);
                let sample = u16::from_be_bytes([row[at], row[at + 1]]).wrapping_add(previous);
                row[at..at + 2].copy_from_slice(&sample.to_be_bytes());
            }
        }
        32 => {
            for at in 1..row.len() {
                row[at] = row[at].wrapping_add(row[at - 1]);
            }

            gather_samples(row, shape.width as usize)?;
        }
        _ => return None,
    }

    Some(())
}

/// Convert a planar 32-bit row to interleaved samples: input `byte * width + sample`,
/// output `sample * 4 + byte`. CONTRACT: `width > 0` and `row.len() == width * 4`, else `None`.
fn gather_samples(row: &mut [u8], width: usize) -> Option<()> {
    if width == 0 || row.len() != width * 4 {
        return None;
    }

    let gathered = row.to_vec();
    for sample in 0..width {
        for byte in 0..4 {
            row[sample * 4 + byte] = gathered[byte * width + sample];
        }
    }

    Some(())
}

/// Unpack one PackBits row into `row` (exactly `row_bytes` output bytes).
/// CONTRACT: control byte >= 0 -> copy next `count + 1` literal bytes; control in
/// `-127..=-1` -> repeat next byte `1 - count` times; `-128` -> no-op. Stops at `row_bytes`;
/// a run that overshoots or a short input -> `None`.
fn unpack_row(packed: &[u8], row: &mut Vec<u8>, row_bytes: usize) -> Option<()> {
    row.clear();
    row.reserve(row_bytes);

    let mut at = 0;
    while row.len() < row_bytes {
        let count = *packed.get(at)? as i8;
        at += 1;

        if count >= 0 {
            let end = at.checked_add(count as usize + 1)?;
            row.extend_from_slice(packed.get(at..end)?);
            at = end;
        } else if count != -128 {
            let value = *packed.get(at)?;
            at += 1;
            row.resize(row.len() + (1 - count as i32) as usize, value);
        }
    }

    // A run that took the row past its own length is a corrupt row; the frame is not drawn.
    (row.len() == row_bytes).then_some(())
}

/// Convert one channel row to one 8-bit value per pixel (`shape.width` samples).
/// UNIT: depth 1 = MSB-first bit (`0x80 >> (i % 8)`) -> 0 or 255; 8 = raw byte; 16 = high
/// byte of a big-endian pair (low byte dropped); 32 = big-endian f32 clamped `0.0..=1.0`,
/// `* 255.0`, rounded. Short row -> `None`.
fn row_samples(row: &[u8], shape: &Shape, samples: &mut Vec<u8>) -> Option<()> {
    let width = shape.width as usize;
    samples.clear();
    samples.reserve(width);

    match shape.depth {
        1 => {
            for index in 0..width {
                samples.push(if row.get(index / 8)? & (0x80 >> (index % 8)) != 0 {
                    255
                } else {
                    0
                });
            }
        }
        8 => {
            if row.len() < width {
                return None;
            }
            samples.extend_from_slice(&row[..width]);
        }
        16 => {
            if row.len() < width * 2 {
                return None;
            }
            for index in 0..width {
                samples.push(row[index * 2]);
            }
        }
        32 => {
            if row.len() < width * 4 {
                return None;
            }
            for index in 0..width {
                let at = index * 4;
                let value = f32::from_be_bytes([row[at], row[at + 1], row[at + 2], row[at + 3]]);
                samples.push((value.clamp(0.0, 1.0) * 255.0).round() as u8);
            }
        }
        _ => return None,
    }

    Some(())
}

/// What one channel's samples mean.
///
/// INVARIANT: channels are read in file order and planes keep that order — colour
/// components first, then optional alpha in the channel past `colour_channels`. `compose`
/// reads planes positionally (Rgb: 3, Cmyk: 4, Gray/Bitmap: 1, Indexed: 3 from palette
/// expansion) and alpha as `planes.last()` iff `has_alpha`.
#[derive(Clone)]
enum Meaning {
    Component,
    /// Palette index -> RGB triple; yielded as 3 component planes (`components = 3`).
    Palette(Box<[u8; 768]>),
}

/// `Meaning` for `channel` (`0..wanted`): channel `== colour_channels` is alpha
/// (`Component`); otherwise colour-dependent — `Indexed` requires `palette` (missing ->
/// `None`), every other mode is `Component`.
fn meaning_of(
    colour: Colour,
    channel: usize,
    colour_channels: usize,
    palette: Option<[u8; 768]>,
) -> Option<Meaning> {
    if channel == colour_channels {
        return Some(Meaning::Component);
    }

    match colour {
        // An indexed document's one channel is an index into the palette its colour
        // mode section holds, so a document whose palette would not be read is one
        // whose samples cannot be turned into a colour at all.
        Colour::Indexed => palette.map(|palette| Meaning::Palette(Box::new(palette))),
        Colour::Rgb | Colour::Cmyk | Colour::Gray | Colour::Bitmap => Some(Meaning::Component),
    }
}

/// Box-filter reducer: source divided into target spans; each target pixel is the average
/// of the source block that maps to it.
///
/// `spans` partitions source indices when `source >= target` and repeats single-index
/// spans when `target > source` (enlargement -> nearest-source copy). This is a box
/// filter, NOT the Triangle filter of
/// `src/ui/preview_window/picture_resize.rs::resample_triangle`; like it, channels are
/// averaged independently (straight alpha, no premultiplication).
struct Reducer {
    /// Target preview size in pixels (nonzero; `decode` rejects zero).
    target_width: usize,
    target_height: usize,
    /// Per target column: `(start source column, span length)`.
    columns: Vec<(usize, usize)>,
    /// Per target row: `(start source row, span length)`.
    rows: Vec<(usize, usize)>,
}

impl Reducer {
    fn new(source_width: u32, source_height: u32, target_width: u32, target_height: u32) -> Self {
        Self {
            target_width: target_width as usize,
            target_height: target_height as usize,
            columns: spans(source_width, target_width),
            rows: spans(source_height, target_height),
        }
    }

    /// Reduce one channel into `components` 8-bit planes (`target_width` × `target_height`).
    ///
    /// Memory: target-sized `planes`, `sums` (`target_width * components` u64) and one
    /// source row (`row`/`samples`/`held`) — never the full document.
    ///
    /// ORDER: source rows are read once in file order. Each target row consumes rows while
    /// `consumed < start + rows`; when target height > source height consecutive target rows
    /// share a start (`spans` repeats), so `taken == 0` averages `held` (the last row read)
    /// instead of reading another row. Target pixel = sum / (`taken` rows × column span),
    /// clamped to 255.
    fn reduce(
        &self,
        picture: &mut Picture,
        shape: &Shape,
        meaning: &Meaning,
        components: usize,
    ) -> Option<Vec<Vec<u8>>> {
        let mut planes = vec![vec![0u8; self.target_width * self.target_height]; components];
        let mut sums = vec![0u64; self.target_width * components];
        let mut row = Vec::new();
        let mut samples = Vec::new();
        // The last source row read, kept for the target rows that have none of their own.
        let mut held = Vec::new();
        let mut consumed = 0usize;

        for (output, (start, rows)) in self.rows.iter().enumerate() {
            sums.fill(0);

            let end = start + rows;
            let mut taken = 0;
            while consumed < end {
                picture.next_row(shape, &mut row)?;
                row_samples(&row, shape, &mut samples)?;
                accumulate(&samples, &self.columns, meaning, &mut sums);
                std::mem::swap(&mut samples, &mut held);
                consumed += 1;
                taken += 1;
            }

            if taken == 0 {
                accumulate(&held, &self.columns, meaning, &mut sums);
                taken = 1;
            }

            let across = taken as u64;
            for column in 0..self.target_width {
                let divisor = across * self.columns[column].1 as u64;
                if divisor == 0 {
                    continue;
                }

                for component in 0..components {
                    let sum = sums[column * components + component];
                    planes[component][output * self.target_width + column] =
                        (sum / divisor).min(255) as u8;
                }
            }
        }

        Some(planes)
    }
}

/// Map each target index to its source span `(start, length)`.
/// CONTRACT: `length >= 1`; `start = min(index * source / target, source - 1)`,
/// `end = min(max((index + 1) * source / target, start + 1), source)` (integer floor).
/// `source >= target` -> disjoint spans partitioning `0..source`; `target > source` ->
/// repeated one-element spans (enlargement); every source index is covered in both cases.
/// `source`/`target` clamped to >= 1.
fn spans(source: u32, target: u32) -> Vec<(usize, usize)> {
    let source = source.max(1) as usize;
    let target = target.max(1) as usize;

    (0..target)
        .map(|index| {
            let start = (index * source / target).min(source - 1);
            let end = (((index + 1) * source) / target).max(start + 1).min(source);
            (start, end - start)
        })
        .collect()
}

/// Add one source row's samples into target-column sums (u64). `Component`: sum the
/// samples of each column span. `Palette`: look up each index's RGB triple
/// (`palette[index * 3 .. +3]`) and sum into 3 sum lanes — indices themselves are never
/// averaged (the average of two indices is a meaningless palette entry).
fn accumulate(samples: &[u8], columns: &[(usize, usize)], meaning: &Meaning, sums: &mut [u64]) {
    match meaning {
        Meaning::Component => {
            for (column, (start, length)) in columns.iter().enumerate() {
                let total: u64 = samples[*start..*start + *length]
                    .iter()
                    .map(|sample| *sample as u64)
                    .sum();
                sums[column] += total;
            }
        }
        // Indices are averaged as their palette RGB colours, never as indices (the average
        // of two indices is a meaningless palette entry).
        Meaning::Palette(palette) => {
            for (column, (start, length)) in columns.iter().enumerate() {
                for sample in &samples[*start..*start + *length] {
                    let at = *sample as usize * 3;
                    sums[column * 3] += palette[at] as u64;
                    sums[column * 3 + 1] += palette[at + 1] as u64;
                    sums[column * 3 + 2] += palette[at + 2] as u64;
                }
            }
        }
    }
}

/// Compose reduced planes into a BGRA frame, top-down, 4 bytes/pixel.
/// INVARIANT: `planes` = colour planes then alpha at `planes.last()` iff `has_alpha`
/// (`decode` pushes `colour_channels + has_alpha` channels). Rgb/Indexed: planes 0,1,2 ->
/// R,G,B; Gray/Bitmap: plane 0 -> grey; Cmyk: planes 0,1,2,3 = C,M,Y,K ->
/// `(255 - c) * (255 - k) / 255` per channel (no ICC/profile conversion).
fn compose(
    colour: Colour,
    has_alpha: bool,
    planes: &[Vec<u8>],
    width: u32,
    height: u32,
) -> Option<Vec<u8>> {
    let count = width as usize * height as usize;
    let mut frame = Vec::with_capacity(count * 4);

    for index in 0..count {
        let (red, green, blue) = match colour {
            Colour::Rgb | Colour::Indexed => (
                *planes.first()?.get(index)?,
                *planes.get(1)?.get(index)?,
                *planes.get(2)?.get(index)?,
            ),
            Colour::Gray | Colour::Bitmap => {
                let grey = *planes.first()?.get(index)?;
                (grey, grey, grey)
            }
            // CMYK: c,m,y,k are 0..=255 ink coverage; screen value = (255 - ink) * (255 - k) / 255.
            Colour::Cmyk => {
                let black = 255 - *planes.get(3)?.get(index)? as u32;
                (
                    ((255 - *planes.first()?.get(index)? as u32) * black / 255) as u8,
                    ((255 - *planes.get(1)?.get(index)? as u32) * black / 255) as u8,
                    ((255 - *planes.get(2)?.get(index)? as u32) * black / 255) as u8,
                )
            }
        };

        let alpha = if has_alpha {
            *planes.last()?.get(index)?
        } else {
            255
        };

        frame.extend_from_slice(&[blue, green, red, alpha]);
    }

    Some(frame)
}

/// Read the indexed-mode palette from the colour mode section: 768 bytes = 256 RGB
/// triples. A shorter section zero-pads the rest; extra bytes are skipped (`seek_over`).
fn read_palette(file: &mut BufReader<File>, length: u64) -> Option<[u8; 768]> {
    let mut palette = [0u8; 768];
    let take = length.min(768) as usize;
    file.read_exact(&mut palette[..take]).ok()?;
    seek_over(file, length - take as u64)?;

    Some(palette)
}

/// Read the RLE row-length table: `channels * height` big-endian entries (`u16` per entry
/// in PSD, `u32` in PSB), channel-major. CONTRACT: rejects `total > decode_budget_bytes()`
/// before allocating; short read -> `None`.
fn read_counts(
    file: &mut BufReader<File>,
    channels: u16,
    height: u32,
    large: bool,
) -> Option<Vec<u32>> {
    let entry = if large { 4 } else { 2 };
    let total = channels as u64 * height as u64 * entry;

    if total > decode_budget_bytes() {
        return None;
    }

    let mut bytes = vec![0u8; total as usize];
    file.read_exact(&mut bytes).ok()?;

    Some(match entry {
        2 => bytes
            .as_chunks::<2>()
            .0
            .iter()
            .map(|chunk| u16::from_be_bytes([chunk[0], chunk[1]]) as u32)
            .collect(),
        _ => bytes
            .as_chunks::<4>()
            .0
            .iter()
            .map(|chunk| u32::from_be_bytes([chunk[0], chunk[1], chunk[2], chunk[3]]))
            .collect(),
    })
}

/// Read a 4-byte (PSD) or 8-byte (PSB) big-endian section length; other widths -> `None`.
fn read_length(file: &mut BufReader<File>, bytes: usize) -> Option<u64> {
    match bytes {
        4 => Some(read_u32(file)? as u64),
        8 => {
            let mut buffer = [0u8; 8];
            file.read_exact(&mut buffer).ok()?;
            Some(u64::from_be_bytes(buffer))
        }
        _ => None,
    }
}

fn read_u16(file: &mut BufReader<File>) -> Option<u16> {
    let mut buffer = [0u8; 2];
    file.read_exact(&mut buffer).ok()?;

    Some(u16::from_be_bytes(buffer))
}

fn read_u32(file: &mut BufReader<File>) -> Option<u32> {
    let mut buffer = [0u8; 4];
    file.read_exact(&mut buffer).ok()?;

    Some(u32::from_be_bytes(buffer))
}

/// Skip `length` bytes forward from the current position. Rejects only `length > i64::MAX`;
/// GOTCHA: seeking past EOF succeeds on a file — a lying section length surfaces at the
/// next read, not here.
fn seek_over(file: &mut BufReader<File>, length: u64) -> Option<()> {
    if length > i64::MAX as u64 {
        return None;
    }

    file.seek(SeekFrom::Current(length as i64)).ok()?;

    Some(())
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Write a minimal raw-compression PSD: `planes.len()` 8-bit channels, 8-bit RGB,
    /// empty colour-mode/resources/layer sections, then the raw channel planes.
    fn write_document(path: &Path, width: u32, height: u32, planes: &[&[u8]]) {
        let mut bytes = Vec::new();
        bytes.extend_from_slice(SIGNATURE);
        bytes.extend_from_slice(&1u16.to_be_bytes());
        bytes.extend_from_slice(&[0u8; 6]);
        bytes.extend_from_slice(&(planes.len() as u16).to_be_bytes());
        bytes.extend_from_slice(&height.to_be_bytes());
        bytes.extend_from_slice(&width.to_be_bytes());
        bytes.extend_from_slice(&8u16.to_be_bytes());
        bytes.extend_from_slice(&3u16.to_be_bytes());
        bytes.extend_from_slice(&0u32.to_be_bytes());
        bytes.extend_from_slice(&0u32.to_be_bytes());
        bytes.extend_from_slice(&0u32.to_be_bytes());
        bytes.extend_from_slice(&0u16.to_be_bytes());
        for plane in planes {
            bytes.extend_from_slice(plane);
        }

        std::fs::write(path, &bytes).unwrap();
    }

    fn temp_path(name: &str) -> std::path::PathBuf {
        std::env::temp_dir().join(name)
    }

    /// A document smaller than the box is enlarged, not refused: each target pixel copies
    /// the source pixel `floor(i * source / target)` it falls in, and the source is read
    /// once.
    #[test]
    fn enlarges_a_document_into_a_box_bigger_than_it() {
        let path = temp_path("rust-hover-preview-psd-smaller.psd");
        write_document(&path, 2, 2, &[&[10, 20, 30, 40], &[0; 4], &[0; 4]]);

        let frame = decode(&path, 4, 4).expect("an enlarged document is a preview");
        std::fs::remove_file(&path).ok();

        assert_eq!(frame.len(), 4 * 4 * 4);
        for y in 0..4u32 {
            for x in 0..4u32 {
                let at = ((y * 4 + x) * 4) as usize;
                let expected = [10u8, 20, 30, 40][((y * 2 / 4) * 2 + (x * 2 / 4)) as usize];
                assert_eq!(
                    frame[at + 2],
                    expected,
                    "the pixel at {x},{y} is the source pixel it falls in"
                );
                assert_eq!(frame[at + 3], 255, "and the document has no transparency");
            }
        }
    }

    /// A document larger than its box is box-averaged: each 2×2 source block becomes one
    /// target pixel (source rows partitioned across target rows, read once).
    #[test]
    fn averages_a_document_into_a_box_smaller_than_it() {
        let path = temp_path("rust-hover-preview-psd-larger.psd");
        let row: Vec<u8> = (0..16).collect();
        write_document(&path, 4, 4, &[&row, &[0; 16], &[0; 16]]);

        let frame = decode(&path, 2, 2).expect("a reduced document is a preview");
        std::fs::remove_file(&path).ok();

        let red: Vec<u8> = (0..4usize).map(|at| frame[at * 4 + 2]).collect();
        assert_eq!(
            red,
            vec![10 / 4, 18 / 4, 42 / 4, 50 / 4],
            "each target pixel is the average of the block that maps to it"
        );
    }
}
