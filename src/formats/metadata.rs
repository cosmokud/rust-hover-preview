//! Read picture metadata (EXIF, IPTC, XMP, C2PA/JUMBF, ICC, MakerNotes) from a file's front
//! window; the app's one metadata reader.
//!
//! Callers: `src/ui/preview_window/load.rs::{load_static_image, load_raw_preview}` apply
//! orientation/ICC; `src/ui/preview_window/dimensions.rs::picture_dimensions` uses orientation;
//! `src/ui/details_card.rs::details_text` shows `FileFacts` + `Metadata::details`;
//! `src/ui/preview_window/pin_info.rs::{capture_verbose, capture_extended}` reads `CompactFacts`.
//!
//! CONTRACT: nothing decodes pixels; parsers walk containers (JPEG segment chain, TIFF IFDs, PNG
//! chunks, WebP RIFF chunks, ISO BMFF boxes, `FUJIFILM` scan) and stop at first malformed length;
//! `scan_for_embedded` then fills still-missing families from raw signatures. Only orientation
//! (EXIF/XMP; `orient_bgra`/`oriented_size`) and ICC (to sRGB by `src/readers/wic_image.rs::to_srgb`)
//! are applied to pixels; exposure compensation and XMP develop settings are never applied (baked
//! into rendered pictures, or raw developer recipes; applying twice is wrong).
//!
//! CONTRACT: `front` reads only [`MAX_METADATA_BYTES`] (2 MiB) from offset 0; absolute offsets
//! past that window are absent values, never I/O reads (camera raws can be hundreds of MB).
//! Parsers fill every family found regardless of [`Settings`]; settings only gate
//! [`Metadata::details`], [`Metadata::orientation`], [`Metadata::icc_profile`] and
//! `MetadataKind::enabled`. EXIF defaults on (`Settings::default`) because orientation lives there.

use once_cell::sync::Lazy;
use std::collections::HashSet;
use std::fs::File;
use std::io::Read;
use std::path::Path;
use std::sync::Mutex;

/// Read limit of the front window; UNIT: bytes from file offset 0 (2 MiB), longer files stop here.
pub(crate) const MAX_METADATA_BYTES: usize = 2 * 1024 * 1024;

/// Copy of the six `AppConfig::metadata_*` switches, snapshotted so one parse runs against one
/// answer and a concurrent tray toggle cannot change an in-flight read; parsers ignore it, consumers gate on it.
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
    /// Shipped defaults: EXIF on, other five off (matches `src/config/config/defaults.rs::DEFAULT_METADATA_*`).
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
    /// Copy the six `metadata_*` flags from an `AppConfig` snapshot; XREF:
    /// `src/ui/preview_window/event_loop.rs::reload_config_under` diffs `pixel_key` across reload.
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

    /// Snapshot from `crate::CONFIG` under its mutex; poisoned lock -> `Self::default()`.
    pub(crate) fn current() -> Self {
        let Ok(config) = crate::CONFIG.lock() else {
            return Self::default();
        };
        Self::of(&config)
    }

    /// Packed key of pixel-affecting switches: UNIT: bit 0 = `exif`, bit 1 = `xmp` (orientation),
    /// bit 2 = `icc` (colour); stored in `src/ui/preview_window/image_cache.rs::ImageCacheKey::metadata`
    /// so a toggle misses the stale frame; IPTC, C2PA, MakerNotes excluded (never change pixels).
    pub(crate) fn pixel_key(self) -> u8 {
        (self.exif as u8) | ((self.xmp as u8) << 1) | ((self.icc as u8) << 2)
    }
}

/// Details-card section: heading plus `(name, value)` rows.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct Section {
    pub(crate) title: &'static str,
    pub(crate) rows: Vec<(String, String)>,
}

/// All metadata families found in one file's front window; each `None` when absent.
#[derive(Clone, Debug, Default)]
pub(crate) struct Metadata {
    pub(crate) exif: Option<Exif>,
    pub(crate) iptc: Option<Iptc>,
    pub(crate) xmp: Option<Xmp>,
    pub(crate) c2pa: Option<C2pa>,
    pub(crate) icc: Option<Icc>,
    pub(crate) maker_notes: Option<MakerNotes>,
}

/// EXIF block: `orientation` is applied to pixels; `rows` are display facts (Make/Model/Exposure/...).
#[derive(Clone, Debug, Default)]
pub(crate) struct Exif {
    pub(crate) orientation: Option<u16>,
    pub(crate) rows: Vec<(String, String)>,
}

/// IPTC-IIM editorial rows (By-line, Caption, ...); never applied to pixels.
#[derive(Clone, Debug, Default)]
pub(crate) struct Iptc {
    pub(crate) rows: Vec<(String, String)>,
}

/// XMP packet: mapped property rows and `tiff:Orientation` parsed as u16; orientation is the fallback when EXIF is off/absent.
#[derive(Clone, Debug, Default)]
pub(crate) struct Xmp {
    pub(crate) orientation: Option<u16>,
    pub(crate) rows: Vec<(String, String)>,
}

/// C2PA/JUMBF provenance box: presence + size measured, never signature-verified.
#[derive(Clone, Debug, Default)]
pub(crate) struct C2pa {
    pub(crate) rows: Vec<(String, String)>,
}

/// Embedded ICC profile (trimmed to its declared length) plus header/description rows.
#[derive(Clone, Debug, Default)]
pub(crate) struct Icc {
    pub(crate) bytes: Vec<u8>,
    pub(crate) rows: Vec<(String, String)>,
}

/// MakerNote summary: only `Maker` and `Bytes` rows, no tag decoding; also filled from CR3 `CMT2`.
#[derive(Clone, Debug, Default)]
pub(crate) struct MakerNotes {
    pub(crate) rows: Vec<(String, String)>,
}

/// Bounds-checked view over the front window (`front` bytes); all offsets are absolute from file
/// start and every read returns `None` past the window end.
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

/// Read all metadata from one file's front window; never errors.
/// ORDER: `front` reads bytes once; detection tries JPEG, TIFF (`II`/`MM`), PNG, WebP, ISO BMFF
/// (`ftyp` at 4..8), `FUJIFILM`, then `scan_for_embedded`. CONTRACT: `front == None` (missing,
/// unreadable, shrunk file) -> empty `Metadata`; malformed lengths stop only that parser; records
/// `compact_facts_of` into `COMPACT_FACTS` under the file's `head::Key` if the mutex is healthy.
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
        // RAF embeds a JPEG; `scan_for_embedded` finds its Exif. Redundant with the unconditional
        // call below (fill-only-missing keeps the scan idempotent).
        scan_for_embedded(&data, &mut metadata);
    }

    // Fill families the container parser did not produce (RAF Exif, PSD IRB, unknown container);
    // only `None` fields are touched, so a parsed family is never overwritten.
    scan_for_embedded(&data, &mut metadata);

    // Memoize compact caption facts from this same parse under the file's `head::Key`; a later
    // `compact_facts` call is a lock + lookup instead of a second file read.
    if let Ok(mut memo) = COMPACT_FACTS.lock() {
        memo.insert(key, compact_facts_of(&metadata, &data));
    }

    metadata
}

/// Read the first [`MAX_METADATA_BYTES`] of `path` and its `head::Key` (path + mtime + len).
/// CONTRACT: `None` if open/metadata/`read_exact` fails (missing or shrunk file); key indexes `COMPACT_FACTS`.
fn front(path: &Path) -> Option<(Vec<u8>, crate::formats::head::Key)> {
    let mut file = File::open(path).ok()?;
    let metadata = file.metadata().ok()?;
    let key = crate::formats::head::Key::of_metadata(path, &metadata);
    let take = usize::try_from(metadata.len().min(MAX_METADATA_BYTES as u64)).ok()?;
    let mut data = vec![0u8; take];
    file.read_exact(&mut data).ok()?;
    Some((data, key))
}

/// Metadata family tag for `CompactFacts::extended` rows and `More Verbose` hover lines.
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
    /// Whether `settings` enables this family's switch (filters `CompactFacts::extended` at display).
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

    /// Short row prefix (`EXIF`, `IPTC`, `XMP`, `C2PA`, `ICC`, `MakerNotes`) used as `"{label} {name}: {value}"`.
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

/// Caption/hover facts cached per file version in `COMPACT_FACTS`.
/// CONTRACT: `exif` = `exif_summary`; `pixel_format` = `src/formats/image_format.rs::pixel_format` of the same
/// front; `extended` = all-family rows for `More Verbose` (`HoverInfoMode::ExtremelyDetailed`), filtered by `MetadataKind::enabled`.
#[derive(Clone, Debug, Default)]
pub(crate) struct CompactFacts {
    pub(crate) exif: Option<String>,
    pub(crate) pixel_format: Option<String>,
    /// Trimmed non-empty `(kind, name, value)` rows in section order EXIF, IPTC, XMP, C2PA, ICC, MakerNotes.
    pub(crate) extended: Vec<(MetadataKind, String, String)>,
}

/// LRU capacity of `COMPACT_FACTS` (`src/cache.rs::BoundedCache`): 256 entries; full cache evicts the
/// least-recently-used entry (never flushes; `clear_compact_facts` empties it).
const COMPACT_FACTS_MAX_ENTRIES: usize = 256;

static COMPACT_FACTS: Lazy<
    Mutex<crate::cache::BoundedCache<crate::formats::head::Key, CompactFacts>>,
> = Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(COMPACT_FACTS_MAX_ENTRIES)));

/// Clear held compact facts (called by `src/app/away_flush.rs::flush_the_caches`); next
/// `compact_facts` re-reads the file. Poisoned lock ignored.
pub(crate) fn clear_compact_facts() {
    if let Ok(mut memo) = COMPACT_FACTS.lock() {
        memo.clear();
    }
}

/// Compact facts for `path`, memoized per `head::Key` (path + mtime + len).
/// CONTRACT: hit = lock + LRU lookup + clone; miss = `read(path)` (fills the memo under its own
/// key) then second lookup (empty if file missing/unreadable, version raced or lock poisoned).
/// XREF: `src/ui/preview_window/pin_info.rs::{capture_verbose, capture_extended}` (and `refresh_pin_info`).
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

/// Build compact caption facts from parsed `Metadata` + the same front. UNIT: `extended` caps at
/// 64 rows total and 120 chars/value; trimmed, empty pairs dropped; family order EXIF, IPTC, XMP, C2PA, ICC, MakerNotes.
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

/// One-line EXIF summary: `Make Model` (only `Model` if it starts with `Make`, ASCII case-insensitive),
/// then optional `Lens`, `Focal Length`, `Aperture`, `Exposure`, `ISO <v>`, joined ` · `; blanks omitted.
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

/// Walk a JPEG segment chain: APP1 (`0xE1`) Exif (`Exif\0\0`, TIFF +6) and XMP
/// (`http://ns.adobe.com/xap/1.0/\0`, payload +29); APP2 (`0xE2`) ICC chunks (segment bytes 12
/// sequence / 13 count / 14.. payload, concatenated sorted by sequence when no ICC yet; gaps/dups
/// unchecked); APP13 (`0xED`) `Photoshop 3.0\0` IRB +14; APP11 (`0xEB`, `JP`) C2PA.
/// GOTCHA: no `0xFF` fill-byte skip (padded marker misparses/aborts; embedded scan fallback); bad
/// length (<2/past window) or `D8`/`D9`/`DA` stops the walk.
fn parse_jpeg(data: &[u8], metadata: &mut Metadata) {
    let mut offset = 2usize;
    let mut icc_chunks: Vec<(u8, Vec<u8>)> = Vec::new();

    while offset + 4 <= data.len() {
        if data[offset] != 0xFF {
            break;
        }
        let marker = data[offset + 1];
        // ORDER: stop at SOI (D8), EOI (D9) or SOS (DA, start of compressed data).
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

/// Walk a TIFF or TIFF-shaped raw (ORF, CR2, DNG, NEF, ARW, PEF, ...) IFD by IFD; UNIT: 12-byte
/// entries (tag u16, kind u16, count u32, inline value at +8 if <=4 bytes else u32 offset;
/// `type_size` = bytes/element); `pending` is LIFO, `seen` + 16-IFD cap guard cycles.
/// GOTCHA: RW2 (`IIU\0`, magic `0x0055`) passes `src/formats/content_type/matchers.rs::is_raw_tiff_variant`
/// but not the magic match below, so its TIFF parse is skipped (embedded Exif scan still runs).
fn parse_tiff(data: &[u8], metadata: &mut Metadata) {
    let little = data.starts_with(b"II");
    let window = Window { data };
    let Some(magic) = window.u16(2, little) else {
        return;
    };

    // 42 = TIFF; 0x4F52/0x5352 = ORF (`IIRO`/`MMOR`/`IIRS`); 0x4352 also accepted; IFD offset is u32 at byte 4.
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
            // UNIT: values <=4 bytes inline at entry+8; larger at u32 offset entry+8; past window -> None.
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
                // Exif IFD (`0x8769`) and GPS IFD (`0x8825`) pointers; pushed onto `pending`.
                0x8769 | 0x8825 => {
                    if let Some(offset) = value.and_then(|v| first_u32(v, kind, little)) {
                        pending.push(offset as usize);
                    }
                }
                // INVARIANT: first valid 0x0112 wins (`orientation` only set while `None`); usually IFD0's.
                0x0112 => {
                    if orientation.is_none() {
                        orientation = value.and_then(|v| first_u16(v, kind, little));
                    }
                }
                // Embedded metadata TIFF tags: 0x02BC XMP, 0x83BB IPTC, 0x8649 IRB, 0x8773 ICC, 0x927C MakerNotes.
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
                // EXIF IFD facts (flat match across all walked IFDs) -> exif_rows: Exposure, Aperture, ISO, Taken, bias, focal, flash, colour, 35mm, lens.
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
                // IFD0 facts -> exif_rows: Make, Model, Software, Modified, Artist, Copyright.
                0x010F => push_text(&mut exif_rows, "Make", value),
                0x0110 => push_text(&mut exif_rows, "Model", value),
                0x0131 => push_text(&mut exif_rows, "Software", value),
                0x0132 => push_text(&mut exif_rows, "Modified", value),
                0x013B => push_text(&mut exif_rows, "Artist", value),
                0x8298 => push_text(&mut exif_rows, "Copyright", value),
                // GPS IFD facts -> gps_rows: Latitude/Longitude Ref + DMS, Altitude.
                0x0001 => push_text(&mut gps_rows, "Latitude Ref", value),
                0x0002 => push_dms(&mut gps_rows, "Latitude", value, kind, little),
                0x0003 => push_text(&mut gps_rows, "Longitude Ref", value),
                0x0004 => push_dms(&mut gps_rows, "Longitude", value, kind, little),
                0x0006 => push_rational(&mut gps_rows, "Altitude", value, kind, little, " m"),
                _ => {}
            }
        }

        // Next IFD pointer follows the entries at ifd+2+count*12; IFD1 is usually the thumbnail.
        if let Some(next) = window.u32(ifd + 2 + count as usize * 12, little) {
            if next != 0 {
                pending.push(next as usize);
            }
        }
    }

    // CONTRACT: first parse wins per field (existing orientation/rows kept); GPS rows appended after EXIF rows.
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

/// Walk PNG chunks: `eXIf` -> `parse_tiff`; `iCCP` -> zlib-inflated ICC; `iTXt`/`tEXt` keyword
/// `XML:com.adobe.xmp` -> `parse_xmp`; `caBX` -> `parse_c2pa`. No CRC check; chunk past window stops.
/// CONTRACT: malformed or truncated chunk payloads are skipped, never slice-panicked: `iCCP`
/// requires a name NUL, a compression-method byte of 0 (zlib) and a stream; `iTXt` requires the
/// compression flag 0 (uncompressed; compressed text is not inflated) and method 0 after its
/// keyword NUL (`png_xmp_text`). Inflate failure is ignored.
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
                // UNIT: iCCP = name NUL, compression-method byte (0 = zlib), zlib stream.
                // CONTRACT: missing method byte, method != 0 or missing stream -> ignored.
                if let Some(nul) = chunk.iter().position(|&b| b == 0) {
                    if chunk.get(nul + 1) == Some(&0) {
                        if let Some(profile) = chunk.get(nul + 2..).and_then(inflate) {
                            take_icc(&profile, metadata);
                        }
                    }
                }
            }
            b"iTXt" | b"tEXt" => {
                if let Some(text) = png_xmp_text(chunk, kind) {
                    parse_xmp(text, metadata);
                }
            }
            b"caBX" => parse_c2pa(chunk, metadata),
            _ => {}
        }

        offset += 12 + length;
    }
}

/// Text of a PNG `tEXt`/`iTXt` chunk only when its keyword is `XML:com.adobe.xmp`; `None` for any
/// other keyword or a chunk too short for the header its kind needs. Never panics on a truncated
/// chunk (every read is `get`).
/// CONTRACT: `tEXt` text follows the keyword NUL. `iTXt` needs the compression-flag byte
/// (`nul + 1`) and method byte (`nul + 2`); both must be 0 (`uncompressed`, zlib), since compressed
/// text is not inflated and is skipped. Text then follows the second of the two NULs after the
/// flag/method pair (language tag NUL, translated keyword NUL), falling back to the remaining
/// bytes when fewer than two NULs follow.
fn png_xmp_text<'a>(chunk: &'a [u8], kind: &[u8]) -> Option<&'a [u8]> {
    let nul = chunk.iter().position(|&b| b == 0)?;
    if chunk.get(..nul)? != b"XML:com.adobe.xmp" {
        return None;
    }
    if kind == b"tEXt" {
        return chunk.get(nul + 1..);
    }
    if *chunk.get(nul + 1)? != 0 || *chunk.get(nul + 2)? != 0 {
        return None;
    }
    let rest = chunk.get(nul + 3..)?;
    Some(
        rest.iter()
            .enumerate()
            .filter(|(_, &b)| b == 0)
            .nth(1)
            .and_then(|(index, _)| rest.get(index + 1..))
            .unwrap_or(rest),
    )
}

/// Walk WebP RIFF chunks (`EXIF`, `XMP `, `ICCP`; odd lengths padded 1 byte): `EXIF` strips an
/// optional `Exif\0\0` prefix then `parse_tiff`; `XMP ` -> `parse_xmp`; `ICCP` -> `take_icc`; past window stops.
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

/// Walk ISO BMFF boxes (CR3, HEIF, AVIF, MP4) for metadata.
/// CONTRACT: `CMT1`/`CMT4` -> `parse_tiff` (IFD0 / GPS), `CMT2` -> synthetic `MakerNotes` (`Maker`
/// from EXIF rows + `Bytes` payload len), `CMT3` -> `parse_xmp`, `caBX` -> `parse_c2pa`; containers
/// `moov`/`trak`/`mdia`/`minf`/`stbl`/`meta` recurse (`meta` skips 4-byte version/flags); `uuid`
/// skips 16-byte user type then recurses. UNIT: 32-bit size/type at 0/+4; size 1 -> 64-bit largesize
/// (header 16), size 0 -> to parent end. Caps: depth 8, 256 boxes/level; bad size stops that level.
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
                // UNIT: 16-byte UUID user type, then nested boxes; recurse only if bytes remain.
                let inner = body + 16;
                if inner < body_end {
                    parse_bmff(data, inner, body_end, depth + 1, metadata);
                }
            }
            b"moov" | b"trak" | b"mdia" | b"minf" | b"stbl" | b"meta" => {
                // `meta` is a full box (4-byte version/flags before children); other listed containers are plain boxes.
                let inner = if kind == b"meta" { body + 4 } else { body };
                parse_bmff(data, inner, body_end, depth + 1, metadata);
            }
            _ => {}
        }

        offset = body_end;
    }
}

/// Last-resort raw-signature scan of the front window for embedded metadata (RAF JPEG, PSD IRB,
/// unknown containers). CONTRACT: only fills fields still `None`; first `find` match per signature,
/// parses the rest of the window from there. Embedded ICC treats first `ICC_PROFILE\0` as single-
/// chunk profile at +14 (index+count skipped); chunk reassembly is only in `parse_jpeg`.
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
                // Embedded ICC: skip chunk index (12) and count (13) bytes; assume single chunk.
                take_icc(&data[at + 14..], metadata);
            }
        }
    }
    if metadata.c2pa.is_none() && find(data, b"jumb").is_some() {
        parse_c2pa(data, metadata);
    }
}

/// Walk Photoshop resource blocks (`8BIM`, u16 id, padded Pascal name, u32 size, padded payload):
/// ids 0x0404 IPTC, 0x040F ICC, 0x0424 XMP; bad bounds stop the walk.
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
        // UNIT: Pascal name at offset+6 = length byte + bytes, total padded to even.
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

/// Parse IPTC-IIM (`0x1C`, record, dataset, u16 BE length, value); non-`0x1C` bytes skipped one at
/// a time to resync; only record 2's mapped datasets become rows; empty values dropped; keywords
/// may repeat. CONTRACT: first non-empty IPTC block wins across calls.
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

        // UNIT: length top bit -> low 15 bits = byte count of big-endian extended length; count > 4 or past window stops.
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
                // CONTRACT: repeated datasets append duplicate names (e.g. Keyword).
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

/// Parse an XMP packet (UTF-8 XML, `roxmltree`) into mapped property rows; `tiff:Orientation` sets
/// `Xmp::orientation` (u16, not a row). Malformed UTF-8/XML or no mapped values -> no-op.
/// Within a packet the last `tiff:Orientation` wins (unparseable -> `None`); across blocks the first
/// `Some` orientation and first non-empty rows are kept separately.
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

    // Properties are namespaced attributes on any element or child elements. A list property (child
    // `rdf:Seq`/`Bag`/`Alt`) records `element_text` (joined `li`); a leaf element records trimmed own
    // text; `li` nodes are skipped (already consumed by list parent).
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
            continue; // Already consumed by the list property's `element_text`.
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

/// Record a C2PA/JUMBF box's presence and size; never verifies anything.
/// CONTRACT: first call wins; rows `Manifest` = `C2PA / JUMBF present`, `Size` = `<length> bytes`
/// (be32 4 bytes before first `jumb`, 0 if absent), `Verified` = `no (signature not checked)`,
/// optional `Assertions` = sorted deduped labels. Signature verification (certificate chain +
/// asset hash) is out of scope; an unverified box is never called authentic.
fn parse_c2pa(data: &[u8], metadata: &mut Metadata) {
    if metadata.c2pa.is_some() {
        return;
    }
    let Some(at) = find(data, b"jumb") else {
        return;
    };
    // UNIT: JUMBF box length is the be32 immediately before its `jumb` type; not validated.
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

    // Labels: first `find` occurrence per needle only, kept if after `at`, not bounded to box length; sorted/deduped.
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

/// Take the first ICC profile and read header/description rows.
/// CONTRACT: rejects `< 132` bytes; trims to declared be32(0) length (`min(len)`) and rejects if
/// trimmed `< 132`; `Icc::bytes` is the trimmed profile. UNIT: version bytes 8 / high nibble of 9,
/// class 12..16, colour space 16..20, tag count be32(128), entries at 132 stride 12.
fn take_icc(profile: &[u8], metadata: &mut Metadata) {
    if metadata.icc.is_some() || profile.len() < 132 {
        return;
    }
    // UNIT: declared length = be32(0); clamp to available payload (short chunk = truncated, not different length).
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

/// Read the first `desc`/`mluc` description tag (first 64 tag-table entries). UNIT: `desc` u32
/// ASCII length at +8, text at +12 (NUL-truncated); `mluc` record count at +8, record size at +12
/// (>=12), first record length at +20 and offset at +24 from tag start, UTF-16BE (odd byte dropped).
/// GOTCHA: malformed entry aborts lookup via `?` (`None`); only `records == 0`/`record_size < 12` continues.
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
                // UNIT: type `desc`, reserved, be32 ASCII length at +8, text at +12.
                let length = be32(tag, 8)? as usize;
                let text = tag.get(12..12 + length)?;
                let end = text.iter().position(|&b| b == 0).unwrap_or(text.len());
                return Some(String::from_utf8_lossy(&text[..end]).trim().to_string());
            }
            b"mluc" => {
                // UNIT: `mluc` count at +8, size at +12, then records (lang 2, country 2, len 4,
                // offset 4) UTF-16BE; only first record read (length +20, offset +24 from tag start).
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

/// Record a MakerNote summary: only `Maker` (the `Make` row in `exif_rows` at call time, else empty)
/// and `Bytes` = `data.len()`; tags not decoded. ORDER: `IFD0` is fully processed before the Exif
/// IFD pointer is popped (standard layout puts `0x927C` there), so `Make` is present; CR3 `CMT2`
/// builds the same rows from `metadata.exif.rows` in `parse_bmff`. CONTRACT: first MakerNotes wins.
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

impl Metadata {
    /// EXIF/XMP orientation to draw at, in `1..=8` (1 = no turn).
    /// ORDER: `exif.orientation` (`settings.exif`) is tried before `xmp.orientation` (`settings.xmp`);
    /// `.or` picks the first `Some` before range validation. CONTRACT: chosen value filtered to
    /// `1..=8`, else 1 — an out-of-range EXIF value shadows a valid XMP value (no fallback).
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

    /// Embedded ICC bytes when `settings.icc`; callers convert to sRGB via `src/readers/wic_image.rs::to_srgb`.
    pub(crate) fn icc_profile(&self, settings: &Settings) -> Option<&[u8]> {
        if !settings.icc {
            return None;
        }
        self.icc.as_ref().map(|icc| icc.bytes.as_slice())
    }

    /// Details-card sections for enabled families: ORDER EXIF, IPTC, XMP, C2PA, ICC (titled `ICC Profile`),
    /// MakerNotes; EXIF/IPTC/XMP only when rows non-empty; C2PA/ICC/MakerNotes whenever present.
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

/// Drawn `(width, height)` after EXIF orientation: swaps for `5..=8`, unchanged for `0..=4`, `>8` or identity.
pub(crate) fn oriented_size(width: u32, height: u32, orientation: u8) -> (u32, u32) {
    if (5..=8).contains(&orientation) {
        (height, width)
    } else {
        (width, height)
    }
}

/// Apply EXIF orientation to a BGRA frame -> `(pixels, width, height)`.
/// UNIT: BGRA 4 bytes/px; `source` should be exactly `width * height * 4` bytes (shorter panics on
/// copy; longer leaves trailing output zero); output len = `source.len()`. CONTRACT: `orientation <= 1`,
/// `> 8`, or zero dimension -> unchanged; `1..=8` applies EXIF mapping; dims swap for `5..=8`.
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
            // UNIT: dest (dx, dy); 2 mirror-H, 3 rot180, 4 mirror-V, 5 transpose, 6 rot90 CW, 7 transverse, 8 rot90 CCW.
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

/// Whether a BGRA frame is entirely black: non-empty and every pixel's B/G/R bytes are 0.
/// CONTRACT: alpha and trailing <4 bytes ignored; empty -> false. Used by
/// `src/ui/preview_window/load.rs::picture_from_codec` to reject all-black raw decodes (`src/formats/codecs.rs::is_raw_extension`).
pub(crate) fn is_black(pixels: &[u8]) -> bool {
    !pixels.is_empty()
        && pixels
            .as_chunks::<4>()
            .0
            .iter()
            .all(|pixel| pixel[0] == 0 && pixel[1] == 0 && pixel[2] == 0)
}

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

/// Size in bytes of one TIFF field element for a type id; unknown type -> 1.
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
    // UNIT: kinds 5 (unsigned u32 RATIONAL) / 10 (SRATIONAL i32 pair); other kinds and zero denominators ignored.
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
    // Suffix ending `/` is a prefix (`f/` -> `f/2.8`); suffix containing `EV` uses `{number:+.1}`;
    // else n>=1 -> `{number:.1}{suffix}`, 0<n<1 -> `1/{:.0}{suffix}`, n<=0 -> `0{suffix}`.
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

/// Format GPS DMS rational triple as decimal degrees (6 decimals).
/// UNIT: kind 5 only; pairs at bytes 0/8/16 (deg, min, sec); degree numerator at 0 used directly
/// (degree denominator at 4 ignored); zero min/sec denominators or other kinds ignored.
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

/// XMP property text: `resource` attribute (any namespace, untrimmed) else joined trimmed `li` texts else own trimmed text.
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

/// Inflate a zlib stream (PNG `iCCP`); decoder error -> `None`.
/// GOTCHA: output uncapped — a crafted `iCCP` can inflate far past the 2 MiB front window.
fn inflate(data: &[u8]) -> Option<Vec<u8>> {
    let mut decoder = flate2::read::ZlibDecoder::new(data);
    let mut out = Vec::new();
    decoder.read_to_end(&mut out).ok()?;
    Some(out)
}

/// General file facts shown above metadata: rows `Name`, `Folder`, `Size` (`human_bytes`),
/// `Modified` (`human_time`), `Type` (uppercase extension or `none`), plus `Resolution` via
/// `with_picture_size`; `Size`/`Modified` omitted if `metadata`/`modified()` fails.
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

    /// Append `Resolution` = `"{width} × {height}"` when `size` is `Some`; consumes and returns self.
    pub(crate) fn with_picture_size(mut self, size: Option<(u32, u32)>) -> Self {
        if let Some((width, height)) = size {
            self.rows
                .push(("Resolution".to_string(), format!("{width} × {height}")));
        }
        self
    }
}

/// Format bytes in 1024-based units: integer `B` below 1024, else one decimal `KB`/`MB`/`GB` (units cap at `GB`).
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

/// UTC date `YYYY-MM-DD` for a file timestamp; empty before Unix epoch. Used by `src/ui/preview_window/pin_info.rs`.
pub(crate) fn human_date(time: std::time::SystemTime) -> String {
    let Ok(since) = time.duration_since(std::time::UNIX_EPOCH) else {
        return String::new();
    };
    let days = (since.as_secs() as i64).div_euclid(86_400);
    let (year, month, day) = civil_from_days(days);
    format!("{year:04}-{month:02}-{day:02}")
}

fn human_time(time: std::time::SystemTime) -> String {
    // GOTCHA: UTC (`YYYY-MM-DD HH:MM UTC`), not local time, via `civil_from_days`; seconds truncated, pre-epoch -> `""`.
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

/// Signed days since 1970-01-01 -> proleptic Gregorian `(year, month 1..=12, day 1..=31)` (Howard Hinnant).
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

#[cfg(test)]
mod png_chunk_tests {
    use super::{parse_png, Metadata};
    use flate2::write::ZlibEncoder;
    use flate2::Compression;
    use std::io::Write;

    /// PNG signature + one chunk (`kind`, `payload`, zero CRC; `parse_png` does not verify CRCs).
    fn png_with_chunk(kind: &[u8; 4], payload: &[u8]) -> Vec<u8> {
        let mut data = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
        data.extend_from_slice(&(payload.len() as u32).to_be_bytes());
        data.extend_from_slice(kind);
        data.extend_from_slice(payload);
        data.extend_from_slice(&[0, 0, 0, 0]);
        data
    }

    fn parse(data: &[u8]) -> Metadata {
        let mut metadata = Metadata::default();
        parse_png(data, &mut metadata);
        metadata
    }

    fn zlib(data: &[u8]) -> Vec<u8> {
        let mut encoder = ZlibEncoder::new(Vec::new(), Compression::default());
        encoder.write_all(data).expect("compress test payload");
        encoder.finish().expect("finish test zlib stream")
    }

    const XMP: &str = r#"<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmp:Rating="4"/></rdf:RDF></x:xmpmeta>"#;

    #[test]
    fn truncated_iccp_chunks_are_skipped_without_panicking() {
        // Name + NUL with no method byte, method != 0, and a missing zlib stream must all be
        // ignored instead of slicing past the end of the chunk.
        for payload in [
            b"profile".as_slice(),
            b"profile\0".as_slice(),
            b"profile\0\0".as_slice(),
            b"profile\0\x01x".as_slice(),
            b"\0".as_slice(),
        ] {
            let metadata = parse(&png_with_chunk(b"iCCP", payload));
            assert!(
                metadata.icc.is_none(),
                "no ICC from malformed iCCP {payload:?}"
            );
        }
    }

    #[test]
    fn an_iccp_chunk_with_method_zero_still_yields_its_icc_profile() {
        let mut profile = vec![0u8; 132];
        profile[0..4].copy_from_slice(&132u32.to_be_bytes());
        profile[8..12].copy_from_slice(b"\x02\x10\x00\x00");
        profile[12..16].copy_from_slice(b"mntr");
        profile[16..20].copy_from_slice(b"RGB ");
        let mut payload = b"icc\0\0".to_vec(); // name, NUL, method 0 (zlib)
        payload.extend_from_slice(&zlib(&profile));

        let metadata = parse(&png_with_chunk(b"iCCP", &payload));
        let icc = metadata.icc.expect("ICC profile decoded");
        assert_eq!(icc.bytes.as_slice(), profile.as_slice());
    }

    #[test]
    fn truncated_itxt_chunks_are_skipped_without_panicking() {
        for payload in [
            b"XML:com.adobe.xmp".as_slice(),
            b"XML:com.adobe.xmp\0".as_slice(),
            b"XML:com.adobe.xmp\0\0".as_slice(),
            b"XML:com.adobe.xmp\0\0\0".as_slice(),
            b"XML:com.adobe.xmp\0\0\0\0".as_slice(),
        ] {
            let metadata = parse(&png_with_chunk(b"iTXt", payload));
            assert!(
                metadata.xmp.is_none(),
                "no XMP from truncated iTXt {payload:?}"
            );
        }
    }

    #[test]
    fn compressed_or_mislabelled_itxt_is_not_parsed_as_xmp() {
        let mut compressed = b"XML:com.adobe.xmp\0\x01\x00\0\0".to_vec();
        compressed.extend_from_slice(&zlib(XMP.as_bytes()));
        let mut bad_method = b"XML:com.adobe.xmp\0\x00\x01\0\0".to_vec();
        bad_method.extend_from_slice(XMP.as_bytes());

        for payload in [compressed, bad_method] {
            let metadata = parse(&png_with_chunk(b"iTXt", &payload));
            assert!(
                metadata.xmp.is_none(),
                "compressed/unknown-method iTXt is ignored"
            );
        }
    }

    #[test]
    fn uncompressed_itxt_xmp_is_still_parsed() {
        let mut payload = b"XML:com.adobe.xmp\0\x00\x00\0\0".to_vec();
        payload.extend_from_slice(XMP.as_bytes());

        let metadata = parse(&png_with_chunk(b"iTXt", &payload));
        let xmp = metadata.xmp.expect("XMP text parsed");
        assert!(xmp
            .rows
            .iter()
            .any(|(name, value)| name == "Rating" && value == "4"));
    }
}
