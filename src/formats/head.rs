//! File-head cache: what a file's first bytes say, independent of its name or config.
//!
//! One read per file/version (`Key` = path + mtime + len), shared by content tables
//! (`src/formats/content_type/probe.rs::Probe::read`), picture reader selection
//! (`src/formats/native_formats.rs::picture_job`) and animated scaling
//! (`src/ui/preview_window/preview_scale.rs::image_is_animated`).
//!
//! ORDER: read a short front (`SHORT_BYTES` = 16) first; if `facts` settles the front
//! (`front`/`nature`), the head stays short and complete only on EOF; otherwise read on to
//! `PROBE_BYTES` (4096). `full` upgrades a held short head. Head facts depend on bytes only,
//! never on configuration, so list edits apply on the next hover.

use std::fs::File;
use std::io::{BufReader, Read, Seek, SeekFrom};
use std::os::windows::fs::MetadataExt;
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex};
use std::time::SystemTime;

use once_cell::sync::Lazy;

use crate::readers::jxl_image;

/// Short front window (16 bytes): covers start-of-file signatures and picture families.
/// 16 covers the RIFF form type at 8..12 (`WEBP` vs `AVI`), the 16-byte `ftyp` header
/// (major brand/minor version) and GIF's 13-byte header; `of` reads only this much unless
/// the front settles nothing.
const SHORT_BYTES: usize = 16;

/// Full head window kept for content tables (4096 bytes). Read when a short front settles
/// nothing or `full` is asked. Nothing past this is kept in `Head::bytes`; picture-header
/// walks in `facts` may seek/read further for structural headers (never pixel data).
pub(crate) const PROBE_BYTES: usize = 4096;

/// Capacity of `HEADS` (`crate::cache::BoundedCache`, LRU eviction); bounds memory for a
/// pointer dragged across a large folder.
const HEADS_MAX_ENTRIES: usize = 512;

/// `BufReader<&mut File>` used by the picture/chunk walks; seeks/reads length-prefixed records.
type Reader<'a> = BufReader<&'a mut File>;

/// What a file's head says about the picture in it, independent of the file name.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) struct PictureNature {
    pub(crate) form: PictureForm,
    /// Whether the file is a sequence in time (`Plays` families or `Unplayable` MNG), not
    /// just a multi-page still (`Paged`); `src/ui/preview_window/preview_scale.rs::image_is_animated`
    /// uses it.
    pub(crate) moves: bool,
    /// True for a TIFF front (camera raws are TIFF). Which raw reader is asked is decided by
    /// byte tables/name, not here: `src/formats/content_type/probe.rs::read` skips the front
    /// fast path when this is set and `src/formats/content_type/probe.rs::classify` applies
    /// `src/formats/content_type/matchers.rs::names_the_container_of_a_raw`.
    pub(crate) container_of_a_raw: bool,
}

/// The form a picture's own bytes declare.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PictureForm {
    /// One frame, or a container with one picture in it.
    Still,
    /// A sequence this app plays; `src/formats/native_formats.rs::picture_job` maps the
    /// family to its `Animated*` reader.
    Plays(PictureFamily),
    /// A sequence with no in-app reader (MNG): drawn as its first frame by the default
    /// `[magick]` engine (`-delete 1--1`, `src/engines/imagemagick_render.rs`).
    Unplayable,
    /// Multiple pages/sizes in an otherwise still container (multi-IFD TIFF, multi-image
    /// ICO/CUR): the first is the picture; `moves` is false.
    Paged,
}

/// The animated families `PictureForm::Plays` can name.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PictureFamily {
    Gif,
    Webp,
    Apng,
    /// HEIF/AVIF sequence (ISO base media, `avis`/`msf1` brands), played through Windows
    /// Media Foundation in `src/readers/heif_sequence.rs` (no in-app HEVC/AV1 decoder).
    Heif,
    /// Animated JPEG XL, decoded by `jxl-oxide` (see `src/readers/jxl_image.rs`).
    Jxl,
}

/// Cached head of one file: bytes kept plus front/nature facts.
pub(crate) struct Head {
    bytes: Vec<u8>,
    complete: bool,
    front: Option<&'static [&'static str]>,
    nature: Option<PictureNature>,
}

impl Head {
    /// Bytes kept for content tables (`<= PROBE_BYTES`; a settled short front may be 16).
    pub(crate) fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    /// CONTRACT: true once `bytes` covers the full `PROBE_BYTES` window or EOF; false for a
    /// settled short front that `full`/`full_with_facts` can upgrade.
    pub(crate) fn complete(&self) -> bool {
        self.complete
    }

    /// Names the front settled without signature tables (picture families, `tif`, ...).
    pub(crate) fn front(&self) -> Option<&'static [&'static str]> {
        self.front
    }

    /// Picture nature when the front is a recognized picture family.
    pub(crate) fn nature(&self) -> Option<PictureNature> {
        self.nature
    }
}

/// Cache key for a head: path + mtime + length; a re-saved or replaced file misses.
#[derive(Clone, PartialEq, Eq, Hash)]
pub(crate) struct Key {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
}

impl Key {
    /// The key for a file whose own entry has already been read.
    pub(crate) fn of_metadata(path: &Path, metadata: &std::fs::Metadata) -> Self {
        Self {
            path: path.to_path_buf(),
            modified: metadata.modified().ok(),
            len: metadata.len(),
        }
    }

    /// The key tuple `(path, modified, len)`.
    /// XREF: `src/readers/audio_track/disk.rs::entry_path` hashes it into the entry file name
    /// and `encode` stores it as the matching stamp; `src/ui/preview_window/pin_info.rs` reads
    /// `.1` for the modified time.
    pub(crate) fn stamp(&self) -> (&Path, Option<SystemTime>, u64) {
        (&self.path, self.modified, self.len)
    }
}

/// One `std::fs::metadata` read per hover: `key` (version), `attributes` (cloud recall
/// flags), `is_file`, `len`.
/// WHY: `src/shell/explorer_hook/locations.rs::normalize_media_path` reads the entry once and
/// hands `Facts` to `is_media_file_with_facts` -> `content_type::of_with_facts` ->
/// `head::of_with_facts`/`full_with_facts`, avoiding repeated metadata reads on the hover
/// thread.
pub(crate) struct Facts {
    key: Key,
    attributes: u32,
    is_file: bool,
}

impl Facts {
    /// Read the directory entry; `None` if `std::fs::metadata` fails.
    pub(crate) fn read(path: &Path) -> Option<Self> {
        let metadata = std::fs::metadata(path).ok()?;

        Some(Self {
            key: Key::of_metadata(path, &metadata),
            attributes: metadata.file_attributes(),
            is_file: metadata.is_file(),
        })
    }

    /// The version of the file this entry was read at, which is what a head and an answer
    /// about a file's content are held under.
    pub(crate) fn key(&self) -> &Key {
        &self.key
    }

    /// Whether reading would trigger a cloud download (`src/shell/cloud_files.rs::is_remote`).
    pub(crate) fn needs_download(&self) -> bool {
        crate::shell::cloud_files::is_remote(self.attributes)
    }

    /// Whether the entry is a file rather than a directory or a device.
    pub(crate) fn is_file(&self) -> bool {
        self.is_file
    }

    /// File length from the entry read; passed to `src/formats/model_formats.rs` matchers that need it.
    pub(crate) fn len(&self) -> u64 {
        self.key.len
    }
}

/// Head of `path`, short front first; reads to `PROBE_BYTES` only if the front settles nothing.
pub(crate) fn of(path: &Path) -> Option<Arc<Head>> {
    held_or_read(path, false, None)
}

/// `of` using an already-read `Facts` (no second metadata read; remote check from attributes).
pub(crate) fn of_with_facts(path: &Path, facts: &Facts) -> Option<Arc<Head>> {
    held_or_read(path, false, Some(facts))
}

/// Head of `path` with the full `PROBE_BYTES` window; upgrades an incomplete held head.
pub(crate) fn full(path: &Path) -> Option<Arc<Head>> {
    held_or_read(path, true, None)
}

/// `full` using an already-read `Facts`.
pub(crate) fn full_with_facts(path: &Path, facts: &Facts) -> Option<Arc<Head>> {
    held_or_read(path, true, Some(facts))
}

/// Cache lookup (`HEADS` by `Key`) then `read`. A held head is returned unless `whole` is true
/// and it is incomplete; `whole` re-reads from the file and replaces the entry.
fn held_or_read(path: &Path, whole: bool, facts: Option<&Facts>) -> Option<Arc<Head>> {
    let key = facts.map_or_else(|| key(path), |facts| facts.key().clone());

    if let Some(head) = held(&key) {
        if !whole || head.complete() {
            return Some(head);
        }
    }

    let remote = facts.map_or_else(
        || crate::shell::cloud_files::needs_download(path),
        Facts::needs_download,
    );
    let head = Arc::new(read(path, whole, remote)?);

    Some(keep(key, head))
}

/// Picture nature from `of(path)`; `None` if the head is unreadable or names no picture family.
/// No pixels decoded; picture-header walks may seek past the head window (see `facts`).
pub(crate) fn picture_nature(path: &Path) -> Option<PictureNature> {
    of(path).and_then(|head| head.nature)
}

/// Key from one `std::fs::metadata`; missing/unreadable file -> `Key { path, modified: None, len: 0 }`.
pub(crate) fn key(path: &Path) -> Key {
    std::fs::metadata(path)
        .map(|metadata| Key::of_metadata(path, &metadata))
        .unwrap_or_else(|_| Key {
            path: path.to_path_buf(),
            modified: None,
            len: 0,
        })
}

static HEADS: Lazy<Mutex<crate::cache::BoundedCache<Key, Arc<Head>>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(HEADS_MAX_ENTRIES)));

fn held(key: &Key) -> Option<Arc<Head>> {
    HEADS.lock().ok()?.get(key).map(Arc::clone)
}

/// Clear `HEADS` on the away flush (`src/app/away_flush.rs::flush_the_caches`); the next hover
/// re-reads from the file.
pub(crate) fn clear_heads() {
    if let Ok(mut heads) = HEADS.lock() {
        heads.clear();
    }
}

fn keep(key: Key, head: Arc<Head>) -> Arc<Head> {
    if let Ok(mut heads) = HEADS.lock() {
        heads.insert(key, Arc::clone(&head));
    }

    head
}

fn read(path: &Path, whole: bool, remote: bool) -> Option<Head> {
    // Remote/cloud-placeholder content is never opened: reading would start a download.
    // Caller falls back to name-only classification (`of` returns None).
    if remote {
        return None;
    }

    let mut file = File::open(path).ok()?;
    let mut bytes = Vec::new();
    let front_bytes = if whole { PROBE_BYTES } else { SHORT_BYTES };
    (&mut file)
        .take(front_bytes as u64)
        .read_to_end(&mut bytes)
        .ok()?;

    let (front, nature) = facts(path, &mut file, &bytes);

    // A settled front (front or nature Some) is the whole answer from bytes; keep it short
    // and incomplete unless `whole`/EOF. An unsettled front reads the rest of the window here
    // so signatures later in the file are seen. `full` upgrades a short settled head on demand.
    let settled = front.is_some() || nature.is_some();
    let mut complete = whole || bytes.len() < front_bytes;
    if !whole && !settled && !complete {
        let at = bytes.len() as u64;
        let rest = (PROBE_BYTES as u64).saturating_sub(at);
        if file.seek(SeekFrom::Start(at)).is_ok()
            && (&mut file).take(rest).read_to_end(&mut bytes).is_ok()
        {
            complete = true;
        }
    }

    Some(Head {
        bytes,
        complete,
        front,
        nature,
    })
}

/// What the front says: front names (picture families, `tif`, ...) and picture nature.
/// Walks may read past the front (PNG `acTL` behind any ancillary chunk, GIF blocks, WebP
/// chunks, ftyp brands, TIFF IFD chain, JXL header via `jxl_image::is_animated`), but
/// walk length-prefixed headers only; no pixels are decoded.
fn facts(
    path: &Path,
    file: &mut File,
    front: &[u8],
) -> (Option<&'static [&'static str]>, Option<PictureNature>) {
    const PNG: [u8; 8] = [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];

    if front.starts_with(&PNG) {
        let animated = png_is_animated(&mut BufReader::new(&mut *file));
        let form = if animated {
            PictureForm::Plays(PictureFamily::Apng)
        } else {
            PictureForm::Still
        };

        return (Some(&["png"]), Some(nature(form, animated, false)));
    }

    if front.starts_with(b"GIF87a") || front.starts_with(b"GIF89a") {
        let animated = gif_is_animated(&mut BufReader::new(&mut *file));
        let form = if animated {
            PictureForm::Plays(PictureFamily::Gif)
        } else {
            PictureForm::Still
        };

        return (Some(&["gif"]), Some(nature(form, animated, false)));
    }

    if front.len() >= 12 && &front[..4] == b"RIFF" && &front[8..12] == b"WEBP" {
        let animated = webp_is_animated(&mut BufReader::new(&mut *file));
        let form = if animated {
            PictureForm::Plays(PictureFamily::Webp)
        } else {
            PictureForm::Still
        };

        return (Some(&["webp"]), Some(nature(form, animated, false)));
    }

    // ISO base media (`ftyp`): brand list decides still vs sequence. Unknown brands return
    // `(None, None)` so `.mov` falls through to the tables.
    //
    // The major brand is not enough: encoders may put `avis` behind a still `avif` major
    // brand (ordinary animated AVIF). Read all compatible brands up to `FTYP_BRANDS_MAX`.
    if front.len() >= 12 && &front[4..8] == b"ftyp" {
        // Compatible brands lie after the 16-byte ftyp header; `ftyp_brands` seeks to offset 16
        // and reads them from the file (not from `front`), bounded by the declared box size and
        // `FTYP_BRANDS_MAX`. Same header-walk shape as `webp_is_animated`; no pixel data.
        let brands = ftyp_brands(&mut BufReader::new(&mut *file), front);

        // Sequence iff any brand is `avis` or `msf1`; `mif1` is the generic HEIF image brand
        // (common on single-image HEIC) and must not trigger sequence handling.
        //
        // `av01` is a codec brand, not a container brand: treat it as AVIF only in the major
        // slot. As a compatible brand it sits behind `heic` on HEIC files; calling those AVIF
        // renames them.
        let major = brands.first().copied().unwrap_or([0; 4]);
        let is_sequence = brands
            .iter()
            .any(|brand| matches!(&brand[..], b"avis" | b"msf1"));
        let is_avif = major == *b"av01"
            || brands
                .iter()
                .any(|brand| matches!(&brand[..], b"avis" | b"avif" | b"msf1"));

        if is_sequence {
            // Sequence: `avis` is AVIF sequence, `msf1` is HEIF sequence. Name `avif` when
            // `is_avif` (major `av01` or an AVIF-sequence brand), else `heic`; form is
            // `Plays(Heif)` with `moves = true`.
            let names: &'static [&'static str] = if is_avif { &["avif"] } else { &["heic"] };

            return (
                Some(names),
                Some(nature(PictureForm::Plays(PictureFamily::Heif), true, false)),
            );
        }

        if is_avif {
            return (
                Some(&["avif"]),
                Some(nature(PictureForm::Still, false, false)),
            );
        }

        if brands.iter().any(|brand| {
            matches!(
                &brand[..],
                b"heic" | b"heix" | b"hevc" | b"hevx" | b"mif1" | b"heim"
            )
        }) {
            return (
                Some(&["heic"]),
                Some(nature(PictureForm::Still, false, false)),
            );
        }

        if brands.iter().any(|brand| brand == b"avci") {
            return (
                Some(&["avci"]),
                Some(nature(PictureForm::Still, false, false)),
            );
        }

        return (None, None);
    }

    // JPEG XL has two front forms: naked codestream (`FF 0A`) or container box `JXL `.
    // Whether it is a sequence lives in the codestream image header (behind container boxes),
    // not in a byte pattern; `src/readers/jxl_image.rs::is_animated` parses that header via `jxl-oxide`.
    //
    // Signature check (`src/readers/jxl_image.rs::begins_like_jxl`) runs first on bytes in hand:
    // this arm sees every file the arms above did not settle, so opening each one would put
    // a header parse on the hover path for a format rarely present.
    if jxl_image::begins_like_jxl(front) {
        if jxl_image::is_animated(path) {
            return (
                Some(&["jxl"]),
                Some(nature(PictureForm::Plays(PictureFamily::Jxl), true, false)),
            );
        }

        return (
            Some(&["jxl"]),
            Some(nature(PictureForm::Still, false, false)),
        );
    }

    // TIFF (`II*\0` / `MM\0*`): the container camera raws (`.dng`, `.cr2`, `.nef`, ...) use.
    // Returns `["tif"]` with `container_of_a_raw = true`;
    // `src/formats/content_type/probe.rs::read` skips the front fast path for it and the byte
    // tables/name settle raw vs picture (`probe.rs::classify`,
    // `src/formats/content_type/matchers.rs::names_the_container_of_a_raw`). Multi-IFD TIFF
    // is `Paged`, otherwise `Still`.
    if front.starts_with(b"II*\0") || front.starts_with(b"MM\0*") {
        let paged =
            tiff_holds_more_than_one_page(&mut BufReader::new(&mut *file), front[0] == b'I');
        let form = if paged {
            PictureForm::Paged
        } else {
            PictureForm::Still
        };

        return (Some(&["tif"]), Some(nature(form, false, true)));
    }

    // ICO (`00 00 01 00`) or CUR (`00 00 02 00`): image count is LE u16 at offset 4; count > 1
    // is `Paged` (sizes, not animation).
    if front.len() >= 6
        && (front[..4] == [0x00, 0x00, 0x01, 0x00] || front[..4] == [0x00, 0x00, 0x02, 0x00])
    {
        let cursor = front[..4] == [0x00, 0x00, 0x02, 0x00];
        let count = u16::from_le_bytes([front[4], front[5]]);
        let form = if count > 1 {
            PictureForm::Paged
        } else {
            PictureForm::Still
        };
        let names: &'static [&'static str] = if cursor { &["cur"] } else { &["ico"] };

        return (Some(names), Some(nature(form, false, false)));
    }

    let names: &'static [&'static str] = if front.starts_with(&[0xFF, 0xD8]) {
        // JPEG: stereo/multi-picture pair (`APP2`) is not counted; first frame only (see `TODO.md`).
        &["jpg"]
    } else if front.starts_with(&[0x8A, b'M', b'N', b'G']) {
        // MNG: multiple-image PNG animation; no in-app reader (`Unplayable`, moves=true), so
        // the default `[magick]` engine draws its first frame.
        return (
            Some(&["mng"]),
            Some(nature(PictureForm::Unplayable, true, false)),
        );
    } else if front.starts_with(b"DDS ") {
        // DDS: header flags may declare mip chain/cubemap/volume; drawn as first surface
        // (`src/readers/dds_image.rs` reads one level/face).
        &["dds"]
    } else if front.starts_with(b"SIMPLE  =") {
        // FITS: header records declare extra axes beyond the picture's two; drawn Still.
        &["fits"]
    } else if front.starts_with(b"gimp xcf ") {
        // XCF: layers are internal structure, not pages; drawn Still.
        &["xcf"]
    } else {
        return (None, None);
    };

    (Some(names), Some(nature(PictureForm::Still, false, false)))
}

/// Maximum brands read by `ftyp_brands`: major + 3 compatible. Bounds work for a file whose
/// declared `ftyp` box is huge (the declared size is untrusted); 4 is past any real brand list.
const FTYP_BRANDS_MAX: usize = 4;

/// Major-brand-first list of an ISO base media `ftyp` box: major brand + up to
/// `FTYP_BRANDS_MAX - 1` compatible brands.
///
/// CONTRACT: returns empty unless `front.len() >= 16` and `front[4..8] == "ftyp"`; otherwise
/// pushes major `front[8..12]`. Reads compatible brands from the file at offset 16 while
/// `at + 4 <= declared` (BE u32 at `front[0..4]`), stopping at EOF; `declared <= 16` yields
/// only the major brand. Bounded by `FTYP_BRANDS_MAX` because the declared size is the file's
/// own untrusted claim.
///
/// WHY: compatible brands are past the 16-byte short front; an animated AVIF is commonly
/// `avif` major with `avis` in the compatible list, and reading only the major brand missed the
/// sequence. Byte-table walk only; no pixels decoded.
fn ftyp_brands(reader: &mut Reader<'_>, front: &[u8]) -> Vec<[u8; 4]> {
    let mut brands = Vec::new();
    if front.len() < 16 || &front[4..8] != b"ftyp" {
        return brands;
    }

    // Major brand is at front[8..12] (requires the 16-byte front from the guard above).
    brands.push([front[8], front[9], front[10], front[11]]);

    // Declared box size (BE u32) bounds the compatible-brand walk.
    let declared = u32::from_be_bytes([front[0], front[1], front[2], front[3]]) as i64;
    if declared <= 16 {
        return brands;
    }

    if reader.seek(SeekFrom::Start(16)).is_err() {
        return brands;
    }

    let mut at = 16i64;
    while at + 4 <= declared && brands.len() < FTYP_BRANDS_MAX {
        let mut brand = [0u8; 4];
        if reader.read_exact(&mut brand).is_err() {
            break;
        }

        brands.push(brand);
        at += 4;
    }

    brands
}

const fn nature(form: PictureForm, moves: bool, container_of_a_raw: bool) -> PictureNature {
    PictureNature {
        form,
        moves,
        container_of_a_raw,
    }
}

/// Whether a PNG has an `acTL` chunk before `IDAT`/`IEND` (APNG).
///
/// APNG is a PNG plus `acTL` ahead of image data; walks chunk headers from offset 8, skips
/// `length + 4` (body + CRC) per chunk, stops at `acTL` (true), `IDAT`/`IEND` (false) or EOF.
/// Nothing decoded; CRCs not checked.
fn png_is_animated(reader: &mut Reader<'_>) -> bool {
    if reader.seek(SeekFrom::Start(8)).is_err() {
        return false;
    }

    let mut header = [0u8; 8];
    while reader.read_exact(&mut header).is_ok() {
        let length = u32::from_be_bytes([header[0], header[1], header[2], header[3]]) as i64;

        if &header[4..8] == b"acTL" {
            return true;
        }
        if &header[4..8] == b"IDAT" || &header[4..8] == b"IEND" {
            return false;
        }

        // Step over the chunk body and its CRC.
        if reader.seek(SeekFrom::Current(length + 4)).is_err() {
            return false;
        }
    }

    false
}

/// Whether a GIF contains a second image block (`0x2C`), i.e. is an animation.
///
/// Walks structural blocks by their length fields: 13-byte header, optional global colour
/// table, then `0x2C` frame (9-byte descriptor, optional local table, LZW code-size byte,
/// length-prefixed sub-blocks), `0x21` extension (label byte + sub-blocks), `0x3B` trailer.
/// Nothing decoded; no pixels read.
fn gif_is_animated(reader: &mut Reader<'_>) -> bool {
    if reader.seek(SeekFrom::Start(0)).is_err() {
        return false;
    }

    // 13-byte header: 6-byte signature (`GIF87a`/`GIF89a`) + 7-byte logical screen descriptor
    // (width/height, packed flags at [10], background, aspect).
    let mut header = [0u8; 13];
    if reader.read_exact(&mut header).is_err() || &header[..3] != b"GIF" {
        return false;
    }

    // Global colour table (if header[10] flag 0x80) precedes the block stream: `0x2C` frame
    // (bounds + optional local table), `0x21` extension (label + sub-blocks), `0x3B` end.
    if header[10] & 0x80 != 0 {
        let table_bytes = 3 * (1u64 << ((header[10] & 0x07) + 1));
        if reader.seek(SeekFrom::Current(table_bytes as i64)).is_err() {
            return false;
        }
    }

    let mut frames = 0usize;
    let mut block = [0u8; 1];

    while reader.read_exact(&mut block).is_ok() {
        match block[0] {
            0x2C => {
                frames += 1;
                if frames > 1 {
                    return true;
                }

                // 9-byte image descriptor: bounds + packed flags at [8]; optional local
                // colour table precedes the LZW data.
                let mut descriptor = [0u8; 9];
                if reader.read_exact(&mut descriptor).is_err() {
                    return false;
                }
                if descriptor[8] & 0x80 != 0 {
                    let table_bytes = 3 * (1u64 << ((descriptor[8] & 0x07) + 1));
                    if reader.seek(SeekFrom::Current(table_bytes as i64)).is_err() {
                        return false;
                    }
                }

                // The LZW code size byte, then the pixel data as sub-blocks.
                if reader.read_exact(&mut block).is_err() || !skip_gif_sub_blocks(reader) {
                    return false;
                }
            }
            0x21 => {
                // An extension's label byte, then its own sub-blocks.
                if reader.read_exact(&mut block).is_err() || !skip_gif_sub_blocks(reader) {
                    return false;
                }
            }
            0x3B => return false,
            // Anything else is not a valid block start; stop walking.
            _ => return false,
        }
    }

    false
}

/// Skip one GIF sub-block run: length byte per block, ending at length 0.
/// Shared by image-data and extension blocks; seeks over bodies, false on EOF/seek error.
fn skip_gif_sub_blocks(reader: &mut Reader<'_>) -> bool {
    let mut length = [0u8; 1];
    loop {
        if reader.read_exact(&mut length).is_err() {
            return false;
        }
        if length[0] == 0 {
            return true;
        }
        if reader.seek(SeekFrom::Current(length[0] as i64)).is_err() {
            return false;
        }
    }
}

/// Whether a WebP carries an `ANIM` chunk (animated extended WebP; frames are `ANMF`).
///
/// Walks RIFF chunks from offset 12 by 8-byte headers + LE u32 length, padded to even; returns
/// true on `ANIM`, false on `VP8 `/`VP8L` (plain picture data, no animation), EOF or seek error.
/// Nothing decoded.
fn webp_is_animated(reader: &mut Reader<'_>) -> bool {
    if reader.seek(SeekFrom::Start(0)).is_err() {
        return false;
    }

    let mut header = [0u8; 12];
    if reader.read_exact(&mut header).is_err() || &header[..4] != b"RIFF" || &header[8..] != b"WEBP"
    {
        return false;
    }

    let mut chunk = [0u8; 8];
    while reader.read_exact(&mut chunk).is_ok() {
        let length = u32::from_le_bytes([chunk[4], chunk[5], chunk[6], chunk[7]]) as i64;

        if &chunk[..4] == b"ANIM" {
            return true;
        }

        // `VP8 `/`VP8L` picture data ends the walk: an animated WebP declares `ANIM` before its
        // frames; a plain WebP is only the picture chunk.
        if &chunk[..4] == b"VP8 " || &chunk[..4] == b"VP8L" {
            return false;
        }

        // Chunks are padded to an even length.
        if reader.seek(SeekFrom::Current(length + length % 2)).is_err() {
            return false;
        }
    }

    false
}

/// Whether TIFF IFD0's next-IFD pointer is non-zero (multi-page TIFF).
///
/// `little_endian` selects LE (`II`) or BE (`MM`) field decoding. Reads IFD0 offset at 4,
/// entry count at IFD0, then the 4-byte next-IFD offset at `ifd0 + 2 + entries * 12`. False
/// on seek/read failure or zero offset; no image data read.
fn tiff_holds_more_than_one_page(reader: &mut Reader<'_>, little_endian: bool) -> bool {
    let u16_of = |bytes: [u8; 2]| {
        if little_endian {
            u16::from_le_bytes(bytes)
        } else {
            u16::from_be_bytes(bytes)
        }
    };
    let u32_of = |bytes: [u8; 4]| {
        if little_endian {
            u32::from_le_bytes(bytes)
        } else {
            u32::from_be_bytes(bytes)
        }
    };

    let mut first = [0u8; 4];
    if reader.seek(SeekFrom::Start(4)).is_err() || reader.read_exact(&mut first).is_err() {
        return false;
    }
    let first = u32_of(first) as u64;
    if first == 0 {
        return false;
    }

    let mut count = [0u8; 2];
    if reader.seek(SeekFrom::Start(first)).is_err() || reader.read_exact(&mut count).is_err() {
        return false;
    }
    let entries = u16_of(count) as u64;

    let mut next = [0u8; 4];
    let after_entries = first + 2 + entries * 12;
    if reader.seek(SeekFrom::Start(after_entries)).is_err() || reader.read_exact(&mut next).is_err()
    {
        return false;
    }

    u32_of(next) != 0
}

#[cfg(test)]
pub(crate) mod tests;
