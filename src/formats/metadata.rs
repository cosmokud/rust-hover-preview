//! What a picture says about itself beside its pixels: EXIF, IPTC, XMP, C2PA, an ICC
//! profile and the camera maker's own notes.
//!
//! This is the app's one metadata reader. It is asked by the picture path, which needs
//! two of these to draw a file the way its author meant it (the orientation the camera
//! wrote, and the colour space it was developed in), and by the details card, which shows
//! the rest. Nothing here decodes a picture: every parser walks a container this app already
//! reads (a JPEG's segment chain, a TIFF's IFDs, a PNG's chunks, a WebP's RIFF chunks, an
//! ISO BMFF box tree) and stops at the first malformed length rather than trusting one.
//!
//! **Bounded reads.** Only the front of the file is read, [`MAX_METADATA_BYTES`] of it,
//! because metadata that matters is written near the front by every camera and every
//! editor, and a camera raw may be hundreds of megabytes. An offset past that window is an
//! absent value, not a read.
//!
//! **The settings are the user's.** Which families are read for display and applied to the
//! pixels is [`Settings`], copied from the configuration; the parser always fills what it
//! can, and [`Metadata::details`] and [`Metadata::orientation`] decide what that means
//! under the settings in force. EXIF is on by default because orientation lives there.
//!
//! **What can be applied to pixels is a short list, and it is a list of facts about the
//! pixels rather than of edits to them**: an orientation tells a viewer how the stored
//! samples are to be turned, and an embedded ICC profile tells it what the numbers mean.
//! Exposure compensation and XMP develop settings are deliberately not applied: they are
//! already baked into the rendered picture (a JPEG) or are the raw developer's recipe for
//! one (a raw), and applying them twice is a wrong picture rather than a more faithful one.

use once_cell::sync::Lazy;
use std::collections::HashSet;
use std::fs::File;
use std::io::Read;
use std::path::Path;
use std::sync::Mutex;

/// How much of the front of a file is read for metadata.
pub(crate) const MAX_METADATA_BYTES: usize = 2 * 1024 * 1024;

/// Which metadata families the configuration has switched on.
///
/// It is a copy of six settings rather than a lock held while parsing, so a hover parses
/// against one answer and a tray click cannot change the meaning of a read that is
/// already under way.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct Settings {
    pub(crate) exif: bool,
    pub(crate) iptc: bool,
    pub(crate) xmp: bool,
    pub(crate) c2pa: bool,
    pub(crate) icc: bool,
    pub(crate) maker_notes: bool,
}

impl Default for Settings {
    /// The shipped answer: EXIF alone, which is orientation and the camera's basic facts.
    fn default() -> Self {
        Self {
            exif: true,
            iptc: false,
            xmp: false,
            c2pa: false,
            icc: false,
            maker_notes: false,
        }
    }
}

impl Settings {
    /// The settings one configuration snapshot holds, which is what a menu draws its
    /// checkmarks from and what a hover applies.
    pub(crate) fn of(config: &crate::config::config::AppConfig) -> Self {
        Self {
            exif: config.metadata_exif,
            iptc: config.metadata_iptc,
            xmp: config.metadata_xmp,
            c2pa: config.metadata_c2pa,
            icc: config.metadata_icc,
            maker_notes: config.metadata_maker_notes,
        }
    }

    /// The settings the configuration holds now.
    pub(crate) fn current() -> Self {
        let Ok(config) = crate::CONFIG.lock() else {
            return Self::default();
        };
        Self::of(&config)
    }

    /// The part of the settings that changes the pixels, as a small key.
    ///
    /// The image cache is keyed on the file and the size asked for; two toggles can give
    /// the same file two different pictures at the same size, so the key has to carry
    /// which ones were in force. Only the families that can turn or colour the picture
    /// are in it: an IPTC caption is not a pixel.
    pub(crate) fn pixel_key(self) -> u8 {
        (self.exif as u8) | ((self.xmp as u8) << 1) | ((self.icc as u8) << 2)
    }
}

/// One metadata family as the details card shows it: a heading and its rows.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct Section {
    pub(crate) title: &'static str,
    pub(crate) rows: Vec<(String, String)>,
}

/// Everything this reader found in one file.
#[derive(Clone, Debug, Default)]
pub(crate) struct Metadata {
    pub(crate) exif: Option<Exif>,
    pub(crate) iptc: Option<Iptc>,
    pub(crate) xmp: Option<Xmp>,
    pub(crate) c2pa: Option<C2pa>,
    pub(crate) icc: Option<Icc>,
    pub(crate) maker_notes: Option<MakerNotes>,
}

/// The EXIF block: the orientation, which is applied, and the facts, which are shown.
#[derive(Clone, Debug, Default)]
pub(crate) struct Exif {
    pub(crate) orientation: Option<u16>,
    pub(crate) rows: Vec<(String, String)>,
}

/// The IPTC-IIM block, which is editorial rather than technical.
#[derive(Clone, Debug, Default)]
pub(crate) struct Iptc {
    pub(crate) rows: Vec<(String, String)>,
}

/// The XMP packet, whose orientation is the EXIF's second witness.
#[derive(Clone, Debug, Default)]
pub(crate) struct Xmp {
    pub(crate) orientation: Option<u16>,
    pub(crate) rows: Vec<(String, String)>,
}

/// A C2PA/JUMBF provenance box: noticed and measured, never called verified.
#[derive(Clone, Debug, Default)]
pub(crate) struct C2pa {
    pub(crate) rows: Vec<(String, String)>,
}

/// An embedded ICC profile and what its own header and description say it is.
#[derive(Clone, Debug, Default)]
pub(crate) struct Icc {
    pub(crate) bytes: Vec<u8>,
    pub(crate) rows: Vec<(String, String)>,
}

/// The camera maker's proprietary block inside EXIF.
#[derive(Clone, Debug, Default)]
pub(crate) struct MakerNotes {
    pub(crate) rows: Vec<(String, String)>,
}

/// Where a value sits in the front window, the way a TIFF tag points at one.
struct Window<'a> {
    data: &'a [u8],
}

impl<'a> Window<'a> {
    fn slice(&self, offset: usize, length: usize) -> Option<&'a [u8]> {
        let end = offset.checked_add(length)?;
        self.data.get(offset..end)
    }

    fn u16(&self, offset: usize, little: bool) -> Option<u16> {
        let bytes = self.slice(offset, 2)?;
        Some(if little {
            u16::from_le_bytes([bytes[0], bytes[1]])
        } else {
            u16::from_be_bytes([bytes[0], bytes[1]])
        })
    }

    fn u32(&self, offset: usize, little: bool) -> Option<u32> {
        let bytes = self.slice(offset, 4)?;
        Some(if little {
            u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])
        } else {
            u32::from_be_bytes([bytes[0], bytes[1], bytes[2], bytes[3]])
        })
    }
}

/// Read the metadata of one file.
///
/// The front of the file is read once and every container parser works on that window.
/// A file that cannot be opened, or that is shorter than its own header claims, answers
/// with nothing rather than an error: metadata is a bonus, never a reason to refuse a
/// preview.
pub(crate) fn read(path: &Path) -> Metadata {
    let Some((data, key)) = front(path) else {
        return Metadata::default();
    };

    let mut metadata = Metadata::default();

    if data.starts_with(&[0xFF, 0xD8]) {
        parse_jpeg(&data, &mut metadata);
    } else if data.starts_with(b"II") || data.starts_with(b"MM") {
        parse_tiff(&data, &mut metadata);
    } else if data.starts_with(&[0x89, b'P', b'N', b'G']) {
        parse_png(&data, &mut metadata);
    } else if data.starts_with(b"RIFF") && data.get(8..12) == Some(b"WEBP") {
        parse_webp(&data, &mut metadata);
    } else if data.get(4..8) == Some(b"ftyp") {
        parse_bmff(&data, 0, data.len(), 0, &mut metadata);
    } else if data.starts_with(b"FUJIFILM") {
        // A RAF is a Fuji directory with a JPEG preview somewhere after it; the scan
        // below finds the Exif segment inside that, which is what Explorer reads too.
        scan_for_embedded(&data, &mut metadata);
    }

    // Whatever the container did not explain, an embedded segment may: a RAF's Exif, a
    // PSD's IRB, a file whose container this reader does not know at all.
    scan_for_embedded(&data, &mut metadata);

    // The compact form a caption's verbose facts read is kept beside the parse that was already
    // made — one pass over the front, so asking for it later is a lookup rather than a second
    // read of the file.
    if let Ok(mut memo) = COMPACT_FACTS.lock() {
        memo.insert(key, compact_facts_of(&metadata, &data));
    }

    metadata
}

/// The front of the file, bounded by [`MAX_METADATA_BYTES`], with the version it was read at
/// beside it — the key the compact facts are held under.
fn front(path: &Path) -> Option<(Vec<u8>, crate::formats::head::Key)> {
    let mut file = File::open(path).ok()?;
    let metadata = file.metadata().ok()?;
    let key = crate::formats::head::Key::of_metadata(path, &metadata);
    let take = usize::try_from(metadata.len().min(MAX_METADATA_BYTES as u64)).ok()?;
    let mut data = vec![0u8; take];
    file.read_exact(&mut data).ok()?;
    Some((data, key))
}

/// One metadata family a file carries, as the extended hover verbosity names its rows.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum MetadataKind {
    Exif,
    Iptc,
    Xmp,
    C2pa,
    Icc,
    MakerNotes,
}

impl MetadataKind {
    /// Whether the configuration's `Metadata` switch for this family is on.
    pub(crate) fn enabled(self, settings: &Settings) -> bool {
        match self {
            Self::Exif => settings.exif,
            Self::Iptc => settings.iptc,
            Self::Xmp => settings.xmp,
            Self::C2pa => settings.c2pa,
            Self::Icc => settings.icc,
            Self::MakerNotes => settings.maker_notes,
        }
    }

    /// The family's heading, for a caption line that names where a fact came from.
    pub(crate) fn label(self) -> &'static str {
        match self {
            Self::Exif => "EXIF",
            Self::Iptc => "IPTC",
            Self::Xmp => "XMP",
            Self::C2pa => "C2PA",
            Self::Icc => "ICC",
            Self::MakerNotes => "MakerNotes",
        }
    }
}

/// What a caption's verbose facts need about a file, in the compact form they are shown in: a
/// one-line EXIF summary and a picture's bit depth and pixel format, plus the rows the
/// `Extremely Detailed` hover verbosity lists for the families the file carries.
#[derive(Clone, Debug, Default)]
pub(crate) struct CompactFacts {
    pub(crate) exif: Option<String>,
    pub(crate) pixel_format: Option<String>,
    /// Name/value rows of every metadata family found, capped so a camera's hundreds of tags do
    /// not become a caption nobody can read.
    pub(crate) extended: Vec<(MetadataKind, String, String)>,
}

/// Entries the compact facts hold before the cache is emptied: what a folder of pins is walked
/// through, and small enough that every entry is a few short strings.
const COMPACT_FACTS_MAX_ENTRIES: usize = 256;

static COMPACT_FACTS: Lazy<
    Mutex<crate::cache::BoundedCache<crate::formats::head::Key, CompactFacts>>,
> = Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(COMPACT_FACTS_MAX_ENTRIES)));

/// Give the compact facts held for captions back, which is what the away timer asks for (see
/// `app::away_flush`): the next caption reads its file again.
pub(crate) fn clear_compact_facts() {
    if let Ok(mut memo) = COMPACT_FACTS.lock() {
        memo.clear();
    }
}

/// The compact facts about the file at `path`, read once per version of it: the parse
/// [`read`] makes fills the memo, and a miss does that parse here.
///
/// It is asked at a pin's take-up for the caption's verbose mode, off the paint of the strip: a
/// hit is a lock and a lookup, and a miss is the same bounded read the preview's own load makes.
pub(crate) fn compact_facts(path: &Path) -> CompactFacts {
    let key = crate::formats::head::key(path);
    if let Some(held) = COMPACT_FACTS
        .lock()
        .ok()
        .and_then(|mut memo| memo.get(&key).cloned())
    {
        return held;
    }

    let _ = read(path);

    COMPACT_FACTS
        .lock()
        .ok()
        .and_then(|mut memo| memo.get(&key).cloned())
        .unwrap_or_default()
}

fn compact_facts_of(metadata: &Metadata, front: &[u8]) -> CompactFacts {
    let mut extended = Vec::new();
    let mut add = |kind: MetadataKind, rows: &[(String, String)]| {
        for (name, value) in rows {
            if extended.len() >= 64 {
                return;
            }
            let name = name.trim();
            let value = value.trim();
            if name.is_empty() || value.is_empty() {
                continue;
            }
            let value: String = value.chars().take(120).collect();
            extended.push((kind, name.to_string(), value));
        }
    };
    if let Some(exif) = &metadata.exif {
        add(MetadataKind::Exif, &exif.rows);
    }
    if let Some(iptc) = &metadata.iptc {
        add(MetadataKind::Iptc, &iptc.rows);
    }
    if let Some(xmp) = &metadata.xmp {
        add(MetadataKind::Xmp, &xmp.rows);
    }
    if let Some(c2pa) = &metadata.c2pa {
        add(MetadataKind::C2pa, &c2pa.rows);
    }
    if let Some(icc) = &metadata.icc {
        add(MetadataKind::Icc, &icc.rows);
    }
    if let Some(notes) = &metadata.maker_notes {
        add(MetadataKind::MakerNotes, &notes.rows);
    }
    CompactFacts {
        exif: metadata.exif.as_ref().and_then(exif_summary),
        pixel_format: crate::formats::image_format::pixel_format(front),
        extended,
    }
}

/// A camera's own facts as one short line: what a person reads to tell one photograph from
/// another, in the order a person says them — the camera, the lens, the focal length, the
/// aperture, the shutter and the ISO. Whatever the file does not carry is left out.
fn exif_summary(exif: &Exif) -> Option<String> {
    let row = |name: &str| {
        exif.rows
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.trim())
            .filter(|value| !value.is_empty())
    };

    let mut parts: Vec<String> = Vec::new();
    let make = row("Make");
    let model = row("Model");
    match (make, model) {
        (Some(make), Some(model))
            if model
                .to_ascii_lowercase()
                .starts_with(&make.to_ascii_lowercase()) =>
        {
            parts.push(model.to_string())
        }
        (Some(make), Some(model)) => parts.push(format!("{make} {model}")),
        (None, Some(model)) => parts.push(model.to_string()),
        (Some(make), None) => parts.push(make.to_string()),
        _ => {}
    }
    if let Some(lens) = row("Lens") {
        parts.push(lens.to_string());
    }
    if let Some(focal) = row("Focal Length") {
        parts.push(focal.to_string());
    }
    if let Some(aperture) = row("Aperture") {
        parts.push(aperture.to_string());
    }
    if let Some(exposure) = row("Exposure") {
        parts.push(exposure.to_string());
    }
    if let Some(iso) = row("ISO") {
        parts.push(format!("ISO {iso}"));
    }

    (!parts.is_empty()).then(|| parts.join(" · "))
}

// ---------------------------------------------------------------------------
// Containers
// ---------------------------------------------------------------------------

/// Walk a JPEG's segment chain: Exif and XMP in APP1, the ICC profile in APP2, the
/// Photoshop resources in APP13 and the C2PA box in APP11.
fn parse_jpeg(data: &[u8], metadata: &mut Metadata) {
    let mut offset = 2usize;
    let mut icc_chunks: Vec<(u8, Vec<u8>)> = Vec::new();

    while offset + 4 <= data.len() {
        if data[offset] != 0xFF {
            break;
        }
        let marker = data[offset + 1];
        // Stand-alone markers, and the start of the compressed data, where a segment
        // walk ends.
        if marker == 0xD8 || marker == 0xD9 || marker == 0xDA {
            break;
        }
        let Some(length) = be16(data, offset + 2).map(usize::from) else {
            break;
        };
        if length < 2 || offset + 2 + length > data.len() {
            break;
        }
        let segment = &data[offset + 4..offset + 2 + length];

        match marker {
            0xE1 if segment.starts_with(b"Exif\0\0") => parse_tiff(&segment[6..], metadata),
            0xE1 if segment.starts_with(b"http://ns.adobe.com/xap/1.0/\0") => {
                parse_xmp(&segment[29..], metadata);
            }
            0xE2 if segment.starts_with(b"ICC_PROFILE\0") && segment.len() > 14 => {
                icc_chunks.push((segment[12], segment[14..].to_vec()));
            }
            0xED if segment.starts_with(b"Photoshop 3.0\0") => {
                parse_irb(&segment[14..], metadata);
            }
            0xEB if segment.starts_with(b"JP") => parse_c2pa(segment, metadata),
            _ => {}
        }

        offset += 2 + length;
    }

    if metadata.icc.is_none() && !icc_chunks.is_empty() {
        icc_chunks.sort_by_key(|(sequence, _)| *sequence);
        let mut profile = Vec::new();
        for (_, chunk) in icc_chunks {
            profile.extend_from_slice(&chunk);
        }
        take_icc(&profile, metadata);
    }
}

/// Walk a TIFF (or a TIFF-shaped raw: ORF, CR2, DNG, NEF, ARW, PEF, ...) IFD by IFD.
fn parse_tiff(data: &[u8], metadata: &mut Metadata) {
    let little = data.starts_with(b"II");
    let window = Window { data };
    let Some(magic) = window.u16(2, little) else {
        return;
    };

    // 42 is the TIFF everybody knows; ORF and CR2 write a maker's own magic where the
    // standard has its number, and the IFD offset is still the fourth field.
    let first = match magic {
        42 | 0x4F52 | 0x4352 | 0x5352 => window.u32(4, little),
        _ => None,
    };
    let Some(first) = first else {
        return;
    };

    let mut pending = vec![first as usize];
    let mut seen = HashSet::new();
    let mut exif_rows: Vec<(String, String)> = Vec::new();
    let mut gps_rows: Vec<(String, String)> = Vec::new();
    let mut orientation = None;

    while let Some(ifd) = pending.pop() {
        if ifd == 0 || !seen.insert(ifd) || seen.len() > 16 {
            continue;
        }
        let Some(count) = window.u16(ifd, little) else {
            continue;
        };
        for index in 0..count as usize {
            let entry = ifd + 2 + index * 12;
            let Some(tag) = window.u16(entry, little) else {
                break;
            };
            let Some(kind) = window.u16(entry + 2, little) else {
                break;
            };
            let Some(items) = window.u32(entry + 4, little) else {
                break;
            };
            let size = type_size(kind).saturating_mul(items as usize);
            // Four bytes or fewer live in the entry itself; more are at the offset it
            // carries. Both are inside the window or absent.
            let value_at = if size <= 4 {
                entry + 8
            } else {
                match window.u32(entry + 8, little) {
                    Some(offset) => offset as usize,
                    None => continue,
                }
            };
            let value = window.slice(value_at, size);

            match tag {
                // The pointers to the two IFDs that are not linked from the header.
                0x8769 | 0x8825 => {
                    if let Some(offset) = value.and_then(|v| first_u32(v, kind, little)) {
                        pending.push(offset as usize);
                    }
                }
                // Orientation: the first one written wins, and it is usually IFD0's.
                0x0112 => {
                    if orientation.is_none() {
                        orientation = value.and_then(|v| first_u16(v, kind, little));
                    }
                }
                // The metadata blocks that live as TIFF tags.
                0x02BC => {
                    if let Some(value) = value {
                        parse_xmp(value, metadata);
                    }
                }
                0x83BB => {
                    if let Some(value) = value {
                        take_iptc(value, metadata);
                    }
                }
                0x8649 => {
                    if let Some(value) = value {
                        parse_irb(value, metadata);
                    }
                }
                0x8773 => {
                    if let Some(value) = value {
                        take_icc(value, metadata);
                    }
                }
                0x927C => {
                    if let Some(value) = value {
                        take_maker_notes(value, &exif_rows, metadata);
                    }
                }
                // The Exif IFD's own facts.
                0x829A => push_rational(&mut exif_rows, "Exposure", value, kind, little, ""),
                0x829D => push_rational(&mut exif_rows, "Aperture", value, kind, little, "f/"),
                0x8827 => push_value(&mut exif_rows, "ISO", value, kind, little),
                0x9003 => push_text(&mut exif_rows, "Taken", value),
                0x9204 => {
                    push_rational(&mut exif_rows, "Exposure Bias", value, kind, little, " EV")
                }
                0x920A => push_rational(&mut exif_rows, "Focal Length", value, kind, little, " mm"),
                0x9209 => push_value(&mut exif_rows, "Flash", value, kind, little),
                0xA001 => push_value(&mut exif_rows, "Color Space", value, kind, little),
                0xA405 => push_value(&mut exif_rows, "Focal Length (35 mm)", value, kind, little),
                0xA434 => push_text(&mut exif_rows, "Lens", value),
                // IFD0's.
                0x010F => push_text(&mut exif_rows, "Make", value),
                0x0110 => push_text(&mut exif_rows, "Model", value),
                0x0131 => push_text(&mut exif_rows, "Software", value),
                0x0132 => push_text(&mut exif_rows, "Modified", value),
                0x013B => push_text(&mut exif_rows, "Artist", value),
                0x8298 => push_text(&mut exif_rows, "Copyright", value),
                // GPS IFD's.
                0x0001 => push_text(&mut gps_rows, "Latitude Ref", value),
                0x0002 => push_dms(&mut gps_rows, "Latitude", value, kind, little),
                0x0003 => push_text(&mut gps_rows, "Longitude Ref", value),
                0x0004 => push_dms(&mut gps_rows, "Longitude", value, kind, little),
                0x0006 => push_rational(&mut gps_rows, "Altitude", value, kind, little, " m"),
                _ => {}
            }
        }

        // The next IFD in the chain: IFD1 is usually the camera's thumbnail.
        if let Some(next) = window.u32(ifd + 2 + count as usize * 12, little) {
            if next != 0 {
                pending.push(next as usize);
            }
        }
    }

    exif_rows.extend(gps_rows);
    if orientation.is_some() || !exif_rows.is_empty() {
        let existing = metadata.exif.get_or_insert_with(Exif::default);
        if existing.orientation.is_none() {
            existing.orientation = orientation;
        }
        if existing.rows.is_empty() {
            existing.rows = exif_rows;
        }
    }
}

/// Walk a PNG's chunks: `eXIf` for EXIF, `iCCP` for the ICC profile, `iTXt`/`tEXt` for
/// XMP, and `caBX` for a C2PA box.
fn parse_png(data: &[u8], metadata: &mut Metadata) {
    let mut offset = 8usize;
    while offset + 12 <= data.len() {
        let Some(length) = be32(data, offset).map(|v| v as usize) else {
            break;
        };
        let Some(kind) = data.get(offset + 4..offset + 8) else {
            break;
        };
        let Some(chunk) = data.get(offset + 8..offset + 8 + length) else {
            break;
        };

        match kind {
            b"eXIf" => parse_tiff(chunk, metadata),
            b"iCCP" => {
                // The profile is named, then NUL, then a zlib stream.
                if let Some(nul) = chunk.iter().position(|&b| b == 0) {
                    if let Some(profile) = inflate(&chunk[nul + 2..]) {
                        take_icc(&profile, metadata);
                    }
                }
            }
            b"iTXt" | b"tEXt" => {
                if let Some(nul) = chunk.iter().position(|&b| b == 0) {
                    let keyword = &chunk[..nul];
                    if keyword == b"XML:com.adobe.xmp" {
                        // iTXt: keyword NUL compression flag, method, language NUL,
                        // translated NUL, then the text.
                        let text = if kind == b"iTXt" {
                            let rest = &chunk[nul + 3..];
                            rest.iter()
                                .enumerate()
                                .filter(|(_, &b)| b == 0)
                                .nth(1)
                                .and_then(|(index, _)| rest.get(index + 1..))
                                .unwrap_or(rest)
                        } else {
                            &chunk[nul + 1..]
                        };
                        parse_xmp(text, metadata);
                    }
                }
            }
            b"caBX" => parse_c2pa(chunk, metadata),
            _ => {}
        }

        offset += 12 + length;
    }
}

/// Walk a WebP's RIFF chunks: EXIF, XMP and the ICC profile each have one.
fn parse_webp(data: &[u8], metadata: &mut Metadata) {
    let mut offset = 12usize;
    while offset + 8 <= data.len() {
        let Some(kind) = data.get(offset..offset + 4) else {
            break;
        };
        let Some(length) = le32(data, offset + 4).map(|v| v as usize) else {
            break;
        };
        let Some(chunk) = data.get(offset + 8..offset + 8 + length) else {
            break;
        };

        match kind {
            b"EXIF" => parse_tiff(chunk.strip_prefix(b"Exif\0\0").unwrap_or(chunk), metadata),
            b"XMP " => parse_xmp(chunk, metadata),
            b"ICCP" => take_icc(chunk, metadata),
            _ => {}
        }

        offset += 8 + length + (length & 1);
    }
}

/// Walk an ISO base media file's boxes (CR3, HEIF, AVIF, MP4).
///
/// Only the boxes that can carry metadata are looked at: Canon's `CMT` boxes (a TIFF,
/// its maker notes, XMP and GPS) in a CR3, and any `uuid` box, whose payload may be one.
/// The walk is depth- and count-bounded, because a box tree is a file's own claim.
fn parse_bmff(data: &[u8], start: usize, end: usize, depth: usize, metadata: &mut Metadata) {
    if depth > 8 {
        return;
    }
    let mut offset = start;
    let mut boxes = 0;

    while offset + 8 <= end && boxes < 256 {
        boxes += 1;
        let Some(size32) = be32(data, offset) else {
            return;
        };
        let Some(kind) = data.get(offset + 4..offset + 8) else {
            return;
        };
        let header = if size32 == 1 {
            match be64(data, offset + 8) {
                Some(size) => (16usize, size as usize),
                None => return,
            }
        } else if size32 == 0 {
            (8usize, end - offset)
        } else {
            (8usize, size32 as usize)
        };
        let (header, size) = header;
        if size < header || offset + size > end {
            return;
        }
        let body = offset + header;
        let body_end = offset + size;

        match kind {
            b"CMT1" => parse_tiff(&data[body..body_end], metadata),
            b"CMT2" => {
                let maker = metadata
                    .exif
                    .as_ref()
                    .and_then(|exif| {
                        exif.rows
                            .iter()
                            .find(|(name, _)| name == "Make")
                            .map(|(_, value)| value.clone())
                    })
                    .unwrap_or_default();
                let mut notes = MakerNotes::default();
                notes.rows.push(("Maker".into(), maker));
                notes
                    .rows
                    .push(("Bytes".into(), (body_end - body).to_string()));
                metadata.maker_notes.get_or_insert(notes);
            }
            b"CMT3" => parse_xmp(&data[body..body_end], metadata),
            b"CMT4" => parse_tiff(&data[body..body_end], metadata),
            b"caBX" => parse_c2pa(&data[body..body_end], metadata),
            b"uuid" => {
                // 16 bytes of user type, then whatever the writer put there.
                let inner = body + 16;
                if inner < body_end {
                    parse_bmff(data, inner, body_end, depth + 1, metadata);
                }
            }
            b"moov" | b"trak" | b"mdia" | b"minf" | b"stbl" | b"meta" => {
                // `meta` is a full box: four bytes of version and flags before its
                // children. The others are plain containers.
                let inner = if kind == b"meta" { body + 4 } else { body };
                parse_bmff(data, inner, body_end, depth + 1, metadata);
            }
            _ => {}
        }

        offset = body_end;
    }
}

/// Find metadata segments wherever they were embedded: a RAF's JPEG, a PSD's
/// resources, a container this reader does not know.
///
/// It is the last resort and it only fills what is still missing, so a well-formed
/// container is never re-read because its bytes happen to contain a signature.
fn scan_for_embedded(data: &[u8], metadata: &mut Metadata) {
    if metadata.exif.is_none() {
        if let Some(at) = find(data, b"Exif\0\0") {
            parse_tiff(&data[at + 6..], metadata);
        }
    }
    if metadata.xmp.is_none() {
        if let Some(at) = find(data, b"http://ns.adobe.com/xap/1.0/\0") {
            parse_xmp(&data[at + 29..], metadata);
        }
    }
    if metadata.iptc.is_none() {
        if let Some(at) = find(data, b"Photoshop 3.0\0") {
            parse_irb(&data[at + 14..], metadata);
        }
    }
    if metadata.icc.is_none() {
        if let Some(at) = find(data, b"ICC_PROFILE\0") {
            if data.len() > at + 14 {
                // The chunk's own index and count, then its share of the profile.
                take_icc(&data[at + 14..], metadata);
            }
        }
    }
    if metadata.c2pa.is_none() && find(data, b"jumb").is_some() {
        parse_c2pa(data, metadata);
    }
}

// ---------------------------------------------------------------------------
// The metadata blocks themselves
// ---------------------------------------------------------------------------

/// Walk a Photoshop resource block ("8BIM" records), which is where a JPEG keeps IPTC,
/// XMP and sometimes an ICC profile.
fn parse_irb(data: &[u8], metadata: &mut Metadata) {
    let mut offset = 0usize;
    while offset + 12 <= data.len() {
        if &data[offset..offset + 4] != b"8BIM" {
            break;
        }
        let Some(id) = be16(data, offset + 4) else {
            break;
        };
        let name_length = data[offset + 6] as usize;
        // A Pascal string: the length byte, the name, then pad to an even offset.
        let size_at = (offset + 6 + 1 + name_length + 1) & !1;
        let Some(size) = be32(data, size_at).map(|v| v as usize) else {
            break;
        };
        let payload_at = size_at + 4;
        let Some(payload) = data.get(payload_at..payload_at + size) else {
            break;
        };

        match id {
            0x0404 => take_iptc(payload, metadata),
            0x040F => take_icc(payload, metadata),
            0x0424 => parse_xmp(payload, metadata),
            _ => {}
        }

        offset = payload_at + size + (size & 1);
    }
}

/// Read IPTC-IIM: the "editorial" block, a sequence of 0x1C-record-dataset entries.
fn take_iptc(data: &[u8], metadata: &mut Metadata) {
    let mut rows: Vec<(String, String)> = Vec::new();
    let mut offset = 0usize;

    while offset + 5 <= data.len() {
        if data[offset] != 0x1C {
            offset += 1;
            continue;
        }
        let record = data[offset + 1];
        let dataset = data[offset + 2];
        let Some(mut length) = be16(data, offset + 3).map(usize::from) else {
            break;
        };
        let mut header = 5usize;

        // A length whose top bit is set is extended: the low bits are how many bytes
        // the real length is written in.
        if length & 0x8000 != 0 {
            let count = length & 0x7FFF;
            if count > 4 || offset + 5 + count > data.len() {
                break;
            }
            length = 0;
            for index in 0..count {
                length = length << 8 | data[offset + 5 + index] as usize;
            }
            header += count;
        }

        let Some(value) = data.get(offset + header..offset + header + length) else {
            break;
        };

        let name = match (record, dataset) {
            (2, 5) => Some("Object"),
            (2, 25) => Some("Keyword"),
            (2, 40) => Some("Instructions"),
            (2, 55) => Some("Date Created"),
            (2, 60) => Some("Time Created"),
            (2, 80) => Some("By-line"),
            (2, 85) => Some("By-line Title"),
            (2, 90) => Some("City"),
            (2, 92) => Some("Location"),
            (2, 95) => Some("Province"),
            (2, 101) => Some("Country"),
            (2, 103) => Some("Original Transmission"),
            (2, 105) => Some("Headline"),
            (2, 110) => Some("Credit"),
            (2, 115) => Some("Source"),
            (2, 116) => Some("Copyright"),
            (2, 118) => Some("Contact"),
            (2, 120) => Some("Caption"),
            (2, 122) => Some("Caption Writer"),
            _ => None,
        };

        if let Some(name) = name {
            let text = String::from_utf8_lossy(value).trim().to_string();
            if !text.is_empty() {
                // Keywords repeat, so the same name is allowed more than once.
                rows.push((name.to_string(), text));
            }
        }

        offset += header + length;
    }

    if rows.is_empty() {
        return;
    }
    let block = metadata.iptc.get_or_insert_with(Iptc::default);
    if block.rows.is_empty() {
        block.rows = rows;
    }
}

/// Read an XMP packet: the RDF properties that a user or another program can see.
fn parse_xmp(data: &[u8], metadata: &mut Metadata) {
    let Ok(text) = std::str::from_utf8(data) else {
        return;
    };
    let text = text.trim_matches(|c: char| c.is_whitespace() || c == '\0');
    let Ok(document) = roxmltree::Document::parse(text) else {
        return;
    };

    let mut rows: Vec<(String, String)> = Vec::new();
    let mut orientation = None;

    // XMP writes a property as an attribute when it is a simple value and as a child
    // element when it is a list, so both shapes are read through one door. A
    // `rdf:Description` is the element that holds the attributes; a list property is the
    // element whose children are `rdf:Seq`/`Bag`/`Alt`, and its items are joined.
    let mut record = |namespace: &str, name: &str, value: String| {
        if value.is_empty() {
            return;
        }
        match (namespace, name) {
            ("http://purl.org/dc/elements/1.1/", "title") => rows.push(("Title".into(), value)),
            ("http://purl.org/dc/elements/1.1/", "description") => {
                rows.push(("Description".into(), value))
            }
            ("http://purl.org/dc/elements/1.1/", "creator") => rows.push(("Creator".into(), value)),
            ("http://purl.org/dc/elements/1.1/", "subject") => rows.push(("Subject".into(), value)),
            ("http://purl.org/dc/elements/1.1/", "rights") => rows.push(("Rights".into(), value)),
            ("http://ns.adobe.com/xap/1.0/", "CreatorTool") => rows.push(("Tool".into(), value)),
            ("http://ns.adobe.com/xap/1.0/", "Rating") => rows.push(("Rating".into(), value)),
            ("http://ns.adobe.com/xap/1.0/", "CreateDate") => rows.push(("Created".into(), value)),
            ("http://ns.adobe.com/xap/1.0/", "ModifyDate") => rows.push(("Modified".into(), value)),
            ("http://ns.adobe.com/tiff/1.0/", "Orientation") => {
                orientation = value.parse::<u16>().ok();
            }
            ("http://ns.adobe.com/tiff/1.0/", "Make") => rows.push(("Make".into(), value)),
            ("http://ns.adobe.com/tiff/1.0/", "Model") => rows.push(("Model".into(), value)),
            ("http://ns.adobe.com/exif/1.0/", "DateTimeOriginal") => {
                rows.push(("Taken".into(), value))
            }
            ("http://ns.adobe.com/exif/1.0/", "ExposureTime") => {
                rows.push(("Exposure".into(), value))
            }
            ("http://ns.adobe.com/exif/1.0/", "FNumber") => rows.push(("Aperture".into(), value)),
            ("http://ns.adobe.com/exif/1.0/", "ISOSpeedRatings") => {
                rows.push(("ISO".into(), value))
            }
            ("http://ns.adobe.com/exif/1.0/", "FocalLength") => {
                rows.push(("Focal Length".into(), value))
            }
            ("http://ns.adobe.com/exif/1.0/", "ExposureBiasValue") => {
                rows.push(("Exposure Bias".into(), value))
            }
            ("http://ns.adobe.com/photoshop/1.0/", "DateCreated") => {
                rows.push(("Created".into(), value))
            }
            ("http://ns.adobe.com/photoshop/1.0/", "Headline") => {
                rows.push(("Headline".into(), value))
            }
            ("http://ns.adobe.com/photoshop/1.0/", "Credit") => rows.push(("Credit".into(), value)),
            ("http://ns.adobe.com/camera-raw-settings/1.0/", "Exposure2012") => {
                rows.push(("XMP Exposure".into(), value))
            }
            ("http://ns.adobe.com/camera-raw-settings/1.0/", "WhiteBalance") => {
                rows.push(("XMP White Balance".into(), value))
            }
            ("http://ns.adobe.com/camera-raw-settings/1.0/", "Temperature") => {
                rows.push(("XMP Temperature".into(), value))
            }
            ("http://ns.adobe.com/camera-raw-settings/1.0/", "HasCrop") => {
                rows.push(("XMP Cropped".into(), value))
            }
            ("http://ns.adobe.com/xap/1.0/rights/", "Marked") => {
                rows.push(("Rights Marked".into(), value))
            }
            ("http://ns.adobe.com/xap/1.0/rights/", "WebStatement") => {
                rows.push(("Rights".into(), value))
            }
            _ => {}
        }
    };

    for node in document.descendants().filter(|node| node.is_element()) {
        for attribute in node.attributes() {
            if let Some(namespace) = attribute.namespace() {
                record(
                    namespace,
                    attribute.name(),
                    attribute.value().trim().to_string(),
                );
            }
        }

        let name = node.tag_name().name();
        if name == "li" {
            continue; // Its list property already read it.
        }
        let has_element_children = node.children().any(|child| child.is_element());
        let is_list = node.children().any(|child| {
            child.is_element() && matches!(child.tag_name().name(), "Seq" | "Bag" | "Alt")
        });
        if is_list {
            record(
                node.tag_name().namespace().unwrap_or(""),
                name,
                element_text(node),
            );
        } else if !has_element_children {
            record(
                node.tag_name().namespace().unwrap_or(""),
                name,
                node.text().unwrap_or("").trim().to_string(),
            );
        }
    }

    if rows.is_empty() && orientation.is_none() {
        return;
    }

    let block = metadata.xmp.get_or_insert_with(Xmp::default);
    if block.orientation.is_none() {
        block.orientation = orientation;
    }
    if block.rows.is_empty() {
        block.rows = rows;
    }
}

/// Notice a C2PA/JUMBF box and measure it.
///
/// What is claimed here is only what the bytes show: a JUMBF superbox and its size.
/// Verifying a manifest means checking a signature against a certificate chain and
/// hashing the asset exactly as the manifest says, which is a job of its own; calling
/// an unverified box "authentic" would be worse than saying nothing.
fn parse_c2pa(data: &[u8], metadata: &mut Metadata) {
    if metadata.c2pa.is_some() {
        return;
    }
    let Some(at) = find(data, b"jumb") else {
        return;
    };
    // The box's own length field is the four bytes before its type.
    let length = at
        .checked_sub(4)
        .and_then(|start| be32(data, start))
        .map(|value| value as usize)
        .unwrap_or(0);

    let mut rows = vec![
        ("Manifest".to_string(), "C2PA / JUMBF present".to_string()),
        ("Size".to_string(), format!("{length} bytes")),
        (
            "Verified".to_string(),
            "no (signature not checked)".to_string(),
        ),
    ];

    // Assertion labels are plain strings inside the box; showing a few names what the
    // manifest is about without pretending to have validated it.
    let mut labels: Vec<String> = Vec::new();
    for needle in [
        &b"c2pa.actions"[..],
        b"c2pa.training-mining",
        b"c2pa.claim",
        b"c2pa.assertion",
        b"c2pa.hash",
        b"c2pa.signature",
        b"digitalSourceType",
        b"trainedAlgorithmicMedia",
    ] {
        if let Some(found) = find(data, needle) {
            let label =
                String::from_utf8_lossy(&data[found..(found + needle.len()).min(data.len())])
                    .to_string();
            if found > at {
                labels.push(label);
            }
        }
    }
    labels.sort();
    labels.dedup();
    if !labels.is_empty() {
        rows.push(("Assertions".to_string(), labels.join(", ")));
    }

    metadata.c2pa = Some(C2pa { rows });
}

/// Take an ICC profile and read its own header and description.
fn take_icc(profile: &[u8], metadata: &mut Metadata) {
    if metadata.icc.is_some() || profile.len() < 132 {
        return;
    }
    // The header says how long the profile is; a chunk shorter than that is a
    // truncated profile rather than a profile of another length.
    let declared = be32(profile, 0).unwrap_or(profile.len() as u32) as usize;
    let length = declared.min(profile.len());
    if length < 132 {
        return;
    }
    let profile = &profile[..length];

    let text = |at: usize, length: usize| -> Option<String> {
        let bytes = profile.get(at..at + length)?;
        Some(String::from_utf8_lossy(bytes).trim().to_string())
    };

    let mut rows = Vec::new();
    rows.push((
        "Version".to_string(),
        format!("{}.{}", profile[8], profile[9] >> 4),
    ));
    if let Some(kind) = text(12, 4) {
        rows.push(("Class".to_string(), kind));
    }
    if let Some(space) = text(16, 4) {
        rows.push(("Color Space".to_string(), space));
    }
    if let Some(description) = icc_description(profile) {
        rows.push(("Description".to_string(), description));
    }
    rows.push(("Bytes".to_string(), length.to_string()));

    metadata.icc = Some(Icc {
        bytes: profile.to_vec(),
        rows,
    });
}

/// The profile's `desc`/`mluc` description tag.
fn icc_description(profile: &[u8]) -> Option<String> {
    let count = be32(profile, 128)? as usize;
    for index in 0..count.min(64) {
        let entry = 132 + index * 12;
        let signature = profile.get(entry..entry + 4)?;
        let offset = be32(profile, entry + 4)? as usize;
        let size = be32(profile, entry + 8)? as usize;
        let tag = profile.get(offset..offset + size)?;

        match signature {
            b"desc" => {
                // type 'desc', reserved, ASCII length, then the text.
                let length = be32(tag, 8)? as usize;
                let text = tag.get(12..12 + length)?;
                let end = text.iter().position(|&b| b == 0).unwrap_or(text.len());
                return Some(String::from_utf8_lossy(&text[..end]).trim().to_string());
            }
            b"mluc" => {
                // type 'mluc', reserved, record count, record size, then records of
                // language, country, length and offset (UTF-16BE).
                let records = be32(tag, 8)? as usize;
                let record_size = be32(tag, 12)? as usize;
                if records == 0 || record_size < 12 {
                    continue;
                }
                let length = be32(tag, 16 + 4)? as usize;
                let at = be32(tag, 16 + 8)? as usize;
                let bytes = tag.get(at..at + length)?;
                let units: Vec<u16> = bytes
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|pair| u16::from_be_bytes([pair[0], pair[1]]))
                    .collect();
                return Some(String::from_utf16_lossy(&units).trim().to_string());
            }
            _ => {}
        }
    }
    None
}

/// Record the maker's proprietary block: who wrote it and how big it is.
fn take_maker_notes(data: &[u8], exif_rows: &[(String, String)], metadata: &mut Metadata) {
    if metadata.maker_notes.is_some() {
        return;
    }
    let maker = exif_rows
        .iter()
        .find(|(name, _)| name == "Make")
        .map(|(_, value)| value.clone())
        .unwrap_or_default();
    metadata.maker_notes = Some(MakerNotes {
        rows: vec![
            ("Maker".to_string(), maker),
            ("Bytes".to_string(), data.len().to_string()),
        ],
    });
}

// ---------------------------------------------------------------------------
// What the settings make of it
// ---------------------------------------------------------------------------

impl Metadata {
    /// The EXIF orientation to draw the picture at, as 1..=8.
    ///
    /// EXIF's is the one a camera writes; XMP's is the one an editor updates. The first
    /// enabled family that has an answer is the answer, and a value outside 1..=8 is the
    /// same as none: a viewer that guessed at a made-up orientation would draw a picture
    /// wrongly rather than plainly.
    pub(crate) fn orientation(&self, settings: &Settings) -> u8 {
        let from_exif = settings
            .exif
            .then(|| self.exif.as_ref().and_then(|exif| exif.orientation))
            .flatten();
        let from_xmp = settings
            .xmp
            .then(|| self.xmp.as_ref().and_then(|xmp| xmp.orientation))
            .flatten();

        from_exif
            .or(from_xmp)
            .filter(|value| (1..=8).contains(value))
            .map(|value| value as u8)
            .unwrap_or(1)
    }

    /// The ICC profile to colour the picture by, when that family is enabled.
    pub(crate) fn icc_profile(&self, settings: &Settings) -> Option<&[u8]> {
        if !settings.icc {
            return None;
        }
        self.icc.as_ref().map(|icc| icc.bytes.as_slice())
    }

    /// The sections the details card shows, one per enabled family that was found.
    pub(crate) fn details(&self, settings: &Settings) -> Vec<Section> {
        let mut sections = Vec::new();

        if settings.exif {
            if let Some(exif) = &self.exif {
                if !exif.rows.is_empty() {
                    sections.push(Section {
                        title: "EXIF",
                        rows: exif.rows.clone(),
                    });
                }
            }
        }
        if settings.iptc {
            if let Some(iptc) = &self.iptc {
                if !iptc.rows.is_empty() {
                    sections.push(Section {
                        title: "IPTC",
                        rows: iptc.rows.clone(),
                    });
                }
            }
        }
        if settings.xmp {
            if let Some(xmp) = &self.xmp {
                if !xmp.rows.is_empty() {
                    sections.push(Section {
                        title: "XMP",
                        rows: xmp.rows.clone(),
                    });
                }
            }
        }
        if settings.c2pa {
            if let Some(c2pa) = &self.c2pa {
                sections.push(Section {
                    title: "C2PA",
                    rows: c2pa.rows.clone(),
                });
            }
        }
        if settings.icc {
            if let Some(icc) = &self.icc {
                sections.push(Section {
                    title: "ICC Profile",
                    rows: icc.rows.clone(),
                });
            }
        }
        if settings.maker_notes {
            if let Some(notes) = &self.maker_notes {
                sections.push(Section {
                    title: "MakerNotes",
                    rows: notes.rows.clone(),
                });
            }
        }

        sections
    }
}

// ---------------------------------------------------------------------------
// Orientation
// ---------------------------------------------------------------------------

/// The size a picture of `width` by `height` is drawn at once an EXIF orientation has
/// been applied: the two are swapped for the four that turn it a quarter.
pub(crate) fn oriented_size(width: u32, height: u32, orientation: u8) -> (u32, u32) {
    if (5..=8).contains(&orientation) {
        (height, width)
    } else {
        (width, height)
    }
}

/// Apply an EXIF orientation to a BGRA frame, returning the pixels and their new size.
///
/// Every orientation is a rearrangement of the same samples: a mirror, a turn, or a
/// mirror and a turn. What the numbers mean is the EXIF table's own; 1 is the identity,
/// and anything outside 1..=8 is treated as it is.
pub(crate) fn orient_bgra(
    source: Vec<u8>,
    width: u32,
    height: u32,
    orientation: u8,
) -> (Vec<u8>, u32, u32) {
    if orientation <= 1 || orientation > 8 || width == 0 || height == 0 {
        return (source, width, height);
    }

    let swaps = (5..=8).contains(&orientation);
    let (out_width, out_height) = if swaps {
        (height, width)
    } else {
        (width, height)
    };
    let mut out = vec![0u8; source.len()];

    for y in 0..height {
        for x in 0..width {
            // Where a source pixel goes in the drawn picture, per the EXIF table.
            let (dx, dy) = match orientation {
                2 => (width - 1 - x, y),
                3 => (width - 1 - x, height - 1 - y),
                4 => (x, height - 1 - y),
                5 => (y, x),
                6 => (height - 1 - y, x),
                7 => (height - 1 - y, width - 1 - x),
                _ => (y, width - 1 - x),
            };
            let from = ((y * width + x) * 4) as usize;
            let to = ((dy * out_width + dx) * 4) as usize;
            out[to..to + 4].copy_from_slice(&source[from..from + 4]);
        }
    }

    (out, out_width, out_height)
}

/// Whether a BGRA frame is entirely black, which is how a raw codec says "I could not"
/// while still handing back a frame.
pub(crate) fn is_black(pixels: &[u8]) -> bool {
    !pixels.is_empty()
        && pixels
            .as_chunks::<4>()
            .0
            .iter()
            .all(|pixel| pixel[0] == 0 && pixel[1] == 0 && pixel[2] == 0)
}

// ---------------------------------------------------------------------------
// Small readers
// ---------------------------------------------------------------------------

fn find(data: &[u8], needle: &[u8]) -> Option<usize> {
    if needle.is_empty() || data.len() < needle.len() {
        return None;
    }
    data.windows(needle.len())
        .position(|window| window == needle)
}

fn be16(data: &[u8], at: usize) -> Option<u16> {
    let bytes = data.get(at..at + 2)?;
    Some(u16::from_be_bytes([bytes[0], bytes[1]]))
}

fn be32(data: &[u8], at: usize) -> Option<u32> {
    let bytes = data.get(at..at + 4)?;
    Some(u32::from_be_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

fn be64(data: &[u8], at: usize) -> Option<u64> {
    let bytes = data.get(at..at + 8)?;
    let mut eight = [0u8; 8];
    eight.copy_from_slice(bytes);
    Some(u64::from_be_bytes(eight))
}

fn le32(data: &[u8], at: usize) -> Option<u32> {
    let bytes = data.get(at..at + 4)?;
    Some(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

/// The size of one TIFF field of a given type.
fn type_size(kind: u16) -> usize {
    match kind {
        1 | 2 | 6 | 7 => 1,
        3 | 8 => 2,
        4 | 9 | 11 => 4,
        5 | 10 | 12 => 8,
        _ => 1,
    }
}

fn first_u16(value: &[u8], kind: u16, little: bool) -> Option<u16> {
    let window = Window { data: value };
    match kind {
        3 => window.u16(0, little),
        4 => window.u32(0, little).map(|v| v as u16),
        _ => None,
    }
}

fn first_u32(value: &[u8], kind: u16, little: bool) -> Option<u32> {
    let window = Window { data: value };
    match kind {
        3 => window.u16(0, little).map(u32::from),
        4 => window.u32(0, little),
        _ => None,
    }
}

fn push_text(rows: &mut Vec<(String, String)>, name: &str, value: Option<&[u8]>) {
    let Some(value) = value else {
        return;
    };
    let end = value.iter().position(|&b| b == 0).unwrap_or(value.len());
    let text = String::from_utf8_lossy(&value[..end]).trim().to_string();
    if !text.is_empty() {
        rows.push((name.to_string(), text));
    }
}

fn push_value(
    rows: &mut Vec<(String, String)>,
    name: &str,
    value: Option<&[u8]>,
    kind: u16,
    little: bool,
) {
    let Some(value) = value else {
        return;
    };
    let window = Window { data: value };
    let number = match kind {
        1 | 7 => value.first().map(|v| v.to_string()),
        3 => window.u16(0, little).map(|v| v.to_string()),
        4 => window.u32(0, little).map(|v| v.to_string()),
        _ => None,
    };
    if let Some(number) = number {
        rows.push((name.to_string(), number));
    }
}

fn push_rational(
    rows: &mut Vec<(String, String)>,
    name: &str,
    value: Option<&[u8]>,
    kind: u16,
    little: bool,
    suffix: &str,
) {
    let Some(value) = value else {
        return;
    };
    let window = Window { data: value };
    // A SRATIONAL is a signed pair, which is what an exposure bias below zero is.
    let (numerator, denominator) = match kind {
        5 => (
            window.u32(0, little).map(i64::from),
            window.u32(4, little).map(i64::from),
        ),
        10 => (
            window.u32(0, little).map(|v| i64::from(v as i32)),
            window.u32(4, little).map(|v| i64::from(v as i32)),
        ),
        _ => (None, None),
    };
    let (Some(numerator), Some(denominator)) = (numerator, denominator) else {
        return;
    };
    if denominator == 0 {
        return;
    }
    let number = numerator as f64 / denominator as f64;
    // An aperture reads as a prefix (f/2.8) and everything else as a unit after the
    // number (1/250, 35 mm, +0.3 EV).
    let text = if let Some(prefix) = suffix.strip_suffix('/') {
        format!("{prefix}/{number:.1}")
    } else if suffix.contains("EV") {
        format!("{number:+.1}{suffix}")
    } else if number >= 1.0 {
        format!("{number:.1}{suffix}")
    } else if number > 0.0 {
        format!("1/{:.0}{suffix}", 1.0 / number)
    } else {
        format!("0{suffix}")
    };
    rows.push((name.to_string(), text));
}

fn push_dms(
    rows: &mut Vec<(String, String)>,
    name: &str,
    value: Option<&[u8]>,
    kind: u16,
    little: bool,
) {
    if kind != 5 {
        return;
    }
    let Some(value) = value else {
        return;
    };
    let window = Window { data: value };
    let (Some(degrees), Some(minutes), Some(seconds)) = (
        window.u32(0, little),
        window.u32(8, little),
        window.u32(16, little),
    ) else {
        return;
    };
    let (Some(minutes_den), Some(seconds_den)) = (window.u32(12, little), window.u32(20, little))
    else {
        return;
    };
    if minutes_den == 0 || seconds_den == 0 {
        return;
    }
    let total = degrees as f64
        + minutes as f64 / minutes_den as f64 / 60.0
        + seconds as f64 / seconds_den as f64 / 3600.0;
    rows.push((name.to_string(), format!("{total:.6}")));
}

/// The text of an XMP property, whether it is written as an attribute, as simple
/// content, or as an RDF list of `li` items.
fn element_text(node: roxmltree::Node<'_, '_>) -> String {
    if let Some(value) = node
        .attributes()
        .find(|attribute| attribute.name() == "resource")
    {
        return value.value().to_string();
    }
    let mut items = Vec::new();
    for item in node
        .descendants()
        .filter(|child| child.is_element() && child.tag_name().name() == "li")
    {
        let text = item.text().unwrap_or("").trim();
        if !text.is_empty() {
            items.push(text.to_string());
        }
    }
    if !items.is_empty() {
        return items.join(", ");
    }
    node.text().unwrap_or("").trim().to_string()
}

/// Inflate a zlib stream (a PNG's compressed ICC profile).
fn inflate(data: &[u8]) -> Option<Vec<u8>> {
    let mut decoder = flate2::read::ZlibDecoder::new(data);
    let mut out = Vec::new();
    decoder.read_to_end(&mut out).ok()?;
    Some(out)
}

// ---------------------------------------------------------------------------
// The details card's own facts, from the file
// ---------------------------------------------------------------------------

/// The general facts about a file the details card shows above its metadata: name,
/// folder, size, date, kind and, for a picture, the size of its picture.
#[derive(Clone, Debug, Default)]
pub(crate) struct FileFacts {
    pub(crate) rows: Vec<(String, String)>,
}

impl FileFacts {
    pub(crate) fn read(path: &Path) -> Self {
        let mut rows = Vec::new();
        rows.push((
            "Name".to_string(),
            path.file_name()
                .map(|name| name.to_string_lossy().to_string())
                .unwrap_or_default(),
        ));
        rows.push((
            "Folder".to_string(),
            path.parent()
                .map(|folder| folder.display().to_string())
                .unwrap_or_default(),
        ));

        if let Ok(metadata) = std::fs::metadata(path) {
            rows.push(("Size".to_string(), human_bytes(metadata.len())));
            if let Ok(modified) = metadata.modified() {
                rows.push(("Modified".to_string(), human_time(modified)));
            }
        }

        rows.push((
            "Type".to_string(),
            path.extension()
                .map(|extension| extension.to_string_lossy().to_ascii_uppercase())
                .unwrap_or_else(|| "none".to_string()),
        ));

        Self { rows }
    }

    /// Add the picture's own size, which is the one fact about an image a file list
    /// cannot show.
    pub(crate) fn with_picture_size(mut self, size: Option<(u32, u32)>) -> Self {
        if let Some((width, height)) = size {
            self.rows
                .push(("Resolution".to_string(), format!("{width} × {height}")));
        }
        self
    }
}

pub(crate) fn human_bytes(bytes: u64) -> String {
    const UNITS: [&str; 4] = ["B", "KB", "MB", "GB"];
    let mut value = bytes as f64;
    let mut unit = 0;
    while value >= 1024.0 && unit + 1 < UNITS.len() {
        value /= 1024.0;
        unit += 1;
    }
    if unit == 0 {
        format!("{bytes} B")
    } else {
        format!("{value:.1} {}", UNITS[unit])
    }
}

/// The calendar date a file's own clock names, in the one spelling the details card's clock
/// uses (`YYYY-MM-DD`, UTC) without the time of day a caption's strip has no room for.
pub(crate) fn human_date(time: std::time::SystemTime) -> String {
    let Ok(since) = time.duration_since(std::time::UNIX_EPOCH) else {
        return String::new();
    };
    let days = (since.as_secs() as i64).div_euclid(86_400);
    let (year, month, day) = civil_from_days(days);
    format!("{year:04}-{month:02}-{day:02}")
}

fn human_time(time: std::time::SystemTime) -> String {
    // A file's own clock is the machine's local time; the card is for a person, so the
    // raw seconds since 1970 are turned by the same arithmetic the rest of the app uses
    // for a date it cannot ask Windows to format.
    let Ok(since) = time.duration_since(std::time::UNIX_EPOCH) else {
        return String::new();
    };
    let seconds = since.as_secs() as i64;
    let days = seconds.div_euclid(86_400);
    let of_day = seconds.rem_euclid(86_400);
    let (year, month, day) = civil_from_days(days);
    format!(
        "{year:04}-{month:02}-{day:02} {:02}:{:02} UTC",
        of_day / 3600,
        (of_day % 3600) / 60
    )
}

/// Days since 1970-01-01 to a civil date (Howard Hinnant's algorithm).
fn civil_from_days(days: i64) -> (i64, u32, u32) {
    let z = days + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let m = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    (if m <= 2 { y + 1 } else { y }, m, d)
}

#[cfg(test)]
mod tests;
