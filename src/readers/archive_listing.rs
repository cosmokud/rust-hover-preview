//! Archive table-of-contents readings, from the archive's own metadata only (no extraction).
//!
//! Per format: zip central directory at the end, 7z header block, rar headers walked from the
//! front, tar 512-byte headers between member data; `.tar.gz` is the one format whose table is
//! not addressable and must be inflated, so its stream is capped (`MAX_INFLATED_BYTES`). Cost of
//! a hover scales with the table, not the archive size (a 5 GB zip lists like a small one).
//!
//! CONTRACT: every read is bounded — entry cap `MAX_ENTRIES_SCAN`, name cap `MAX_NAME_CHARS`,
//! and every loop checks the caller's `cancel: Option<&AtomicBool>` (`Listing::at_cap`); a hover
//! that has moved on stops reading.
//!
//! Formats outside the in-app readers (cab, iso, lzh, ...) are listed by the PeaZip engine:
//! `src/engines/peazip_render.rs` asks for the table of contents, `engine_listing` (in
//! `src/readers/archive_listing/engine_reports.rs`) parses its report into the same `Listing`
//! shape, and `remember_engine_listing` stores it under the same `ListingKey` in the same
//! `LISTINGS` cache — one read serves the measure pass, the render pass and later hovers.
//! Nothing in this module launches a process: an engine archive not yet answered has no listing
//! here.

use crate::config::config::decode_budget_bytes;
use once_cell::sync::Lazy;
use std::fs::File;
use std::io::Read;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};
use std::time::SystemTime;

mod engine_reports;

pub(crate) use engine_reports::{
    arc_listing, engine_listing, stream_listing, zpaq_listing, zstd_listing,
};

/// Entry cap per scan: `Listing::at_cap` stops the loop and sets `scan_capped` (totals are then
/// a lower bound). Bounds per-hover cost when the pointer sweeps a folder of archives.
const MAX_ENTRIES_SCAN: usize = 20_000;

/// Decompressed-stream cap for one `.tar.gz` listing (`Read::take` on the `GzDecoder`; 64 MiB):
/// the one format whose table is not addressable, so the inflated stream itself is bounded.
const MAX_INFLATED_BYTES: u64 = 64 * 1024 * 1024;

/// Max characters kept of one entry name (`char::take`, not bytes). Cut, never dropped: a long
/// name still names an entry the archive holds.
const MAX_NAME_CHARS: usize = 300;

/// Bytes read by `read_probe` to identify a format: 512-byte tar header (magic at 257..262)
/// plus 8 bytes slack; all other signatures (`PK`, `7z`, `Rar!`, gzip) sit at byte 0.
const PROBE_BYTES: usize = 512 + 8;

/// Count backstop for `LISTINGS` (LRU cap). The real bound is the shared `others_cache_mb` byte
/// budget (`src/config/config/defaults.rs::others_cache_limit_bytes`,
/// `src/others_cache.rs::trim`) measured by `bytes_of`; this cap keeps a folder of empty archives
/// from growing the map past what that byte estimate sees.
const LISTING_CACHE_MAX_ENTRIES: usize = 256;

/// Archive container kind. `kind_of` picks it by magic bytes first, file extension/name second
/// (e.g. self-extracting zip starts with `MZ`; tar without `ustar` magic is still `.tar`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ArchiveKind {
    Zip,
    SevenZ,
    Rar,
    Tar,
    TarGz,
}

/// One thing an archive holds.
#[derive(Debug, Clone)]
pub(crate) struct ArchiveEntry {
    /// Entry path inside the archive as `normalize_name` writes it: `/`-separated, no leading or
    /// trailing `/`, control chars stripped. Display key and `entry_bytes` lookup key only —
    /// never used as a filesystem path.
    pub(crate) name: String,
    /// CONTRACT: unpacked size in bytes; 0 for directories and for single-stream members whose
    /// tool cannot report a size.
    pub(crate) size: u64,
    /// Space the entry takes in the archive where the format states it per entry.
    /// `Some`: in-app zip (`compressed_size`), zstd tool table, and `engine_listing` when the
    /// report's `Packed Size` is numeric. `None`: in-app 7z/rar/tar (solid/block accounting),
    /// FreeArc, zpaq, single-stream members.
    pub(crate) packed: Option<u64>,
    /// Directory entry; excluded from both totals (`settle_totals`).
    pub(crate) is_dir: bool,
    /// Per-entry encryption flag for zip/rar; 7z sets it archive-wide when any block uses
    /// `SEVENZ_AES_METHOD` (7z has no per-entry flag).
    pub(crate) encrypted: bool,
}

/// What an archive holds, and what could be said about reading it.
#[derive(Debug, Clone)]
pub(crate) struct Listing {
    pub(crate) entries: Vec<ArchiveEntry>,
    /// UNIT: archive size on disk in bytes (caller's metadata; engine report's `file_size`).
    pub(crate) file_size: u64,
    /// Sum of `size` over non-directory entries read (`u64` saturating).
    pub(crate) total_size: u64,
    /// Sum of `packed` over non-directory entries; `None` if any file entry has `packed == None`
    /// (a format that cannot state per-entry compressed size cannot state the sum).
    pub(crate) packed_total: Option<u64>,
    /// Scan stopped early — entry cap reached OR caller cancel flag set — so totals are lower
    /// bounds; `read_zip`/`read_sevenz`/`read_rar`/`collect_tar` all set it via `at_cap`.
    pub(crate) scan_capped: bool,
    /// Archive could not be read to the end; `entries` holds what was reached. Set on an
    /// entry-enumeration error after at least one entry (first-entry error -> `None` listing)
    /// and by `src/engines/peazip_render.rs::list` on non-zero tool exit.
    pub(crate) read_truncated: bool,
    /// Archive's own file table is encrypted (7z `PasswordRequired`), so nothing can be listed
    /// without a password; `entries` is empty.
    pub(crate) encrypted_headers: bool,
    /// Entry belongs to a split volume set (`unrar` `header.is_split()`; RAR listing only).
    pub(crate) multi_volume: bool,
}

impl Listing {
    fn new() -> Self {
        Self {
            entries: Vec::new(),
            file_size: 0,
            total_size: 0,
            packed_total: Some(0),
            scan_capped: false,
            read_truncated: false,
            encrypted_headers: false,
            multi_volume: false,
        }
    }

    /// Unlistable archive: `encrypted_headers = true`, no entries (7z `PasswordRequired`).
    fn encrypted_headers(file_size: u64) -> Self {
        Self {
            encrypted_headers: true,
            file_size,
            ..Self::new()
        }
    }

    /// Whether the scan must stop: entries reached `MAX_ENTRIES_SCAN` or the caller's `cancel`
    /// flag is set (loads `Ordering::Relaxed`). Callers set `scan_capped = true` on `true`.
    fn at_cap(&self, cancel: Option<&AtomicBool>) -> bool {
        self.entries.len() >= MAX_ENTRIES_SCAN
            || cancel.is_some_and(|cancel| cancel.load(Ordering::Relaxed))
    }

    fn push(
        &mut self,
        name: String,
        size: u64,
        packed: Option<u64>,
        is_dir: bool,
        encrypted: bool,
    ) {
        self.entries.push(ArchiveEntry {
            name,
            size,
            packed,
            is_dir,
            encrypted,
        });
    }

    /// Recompute `total_size` and `packed_total` from `entries`: directories excluded from both;
    /// `packed_total` becomes `None` as soon as one file entry has `packed == None`, otherwise
    /// `Some(sum)` (saturating).
    fn settle_totals(&mut self) {
        let mut total = 0u64;
        let mut packed = Some(0u64);

        for entry in self.entries.iter().filter(|entry| !entry.is_dir) {
            total = total.saturating_add(entry.size);
            packed = entry
                .packed
                .and_then(|entry_packed| packed.map(|sum| sum.saturating_add(entry_packed)));
        }

        self.total_size = total;
        self.packed_total = packed;
    }
}

// -------------------------------------------------------------------- reading

/// Listing for `path`, from `LISTINGS` when the file version matches, else read by the in-app
/// reader (`read_listing`) and cached.
///
/// CONTRACT: `None` if metadata fails, `kind_of` matches no in-app reader (engine-only formats
/// included), or the reader fails; `cancel` is forwarded to the reader loops. `LISTINGS` lock is
/// released before `trim()` runs.
/// ORDER: read -> `settle_totals` -> insert into `LISTINGS` -> `src/others_cache.rs::trim`.
pub(crate) fn listing_for(path: &Path, cancel: Option<&AtomicBool>) -> Option<Arc<Listing>> {
    let metadata = std::fs::metadata(path).ok()?;
    let key = ListingKey::of(path, &metadata);

    if let Ok(mut cache) = LISTINGS.lock() {
        if let Some(listing) = cache.get(&key) {
            return Some(Arc::clone(listing));
        }
    }

    let mut listing = read_listing(path, metadata.len(), cancel)?;
    listing.settle_totals();
    let listing = Arc::new(listing);

    if let Ok(mut cache) = LISTINGS.lock() {
        cache.insert(key, Arc::clone(&listing));
    }

    // Evict over the shared `others_cache_mb` budget now, not at the next archive read
    // (`src/others_cache.rs::trim`; `LISTINGS` lock already released).
    crate::others_cache::trim();

    Some(listing)
}

/// Whether `LISTINGS` already holds a listing for this version of `path`.
///
/// CONTRACT: cache probe only — one `std::fs::metadata` + key compare under the lock, no archive
/// read, `false` on metadata failure or poisoned lock. Asked by the PeaZip path before launching
/// a tool (XREF: `src/engines/peazip_render.rs::listed` / `request`,
/// `src/ui/preview_window/engine_render.rs::peazip_render_is_due`).
pub(crate) fn is_listed(path: &Path) -> bool {
    let Ok(metadata) = std::fs::metadata(path) else {
        return false;
    };
    let key = ListingKey::of(path, &metadata);

    LISTINGS
        .lock()
        .map(|cache| cache.contains_key(&key))
        .unwrap_or(false)
}

/// Raw bytes of one archive entry, looked up by the name a `Listing` gave it.
///
/// Caller: `src/readers/comic_preview.rs::decode` reads the first page of a comic figure without
/// extracting the archive. Zip walks raw entry names and decodes only the matching entry; rar
/// walks headers in order with `skip` (which may decompress preceding members in a solid
/// archive) and reads the match. `name` must be in `normalize_name` form (the form
/// `Listing::entries` holds), not raw archive spelling.
///
/// CONTRACT: `limit = decode_budget_bytes()` (`src/config/config/defaults.rs`) caps the read.
/// Zip truncates the entry at `limit` (returns the partial bytes); rar refuses with `None` when
/// the declared unpacked size exceeds `limit`.
///
/// Only Zip and Rar are answered (`.cbz` / `.cbr`, the comic containers); 7z, tar and tar.gz
/// return `None`.
pub(crate) fn entry_bytes(path: &Path, name: &str) -> Option<Vec<u8>> {
    let limit = decode_budget_bytes();

    match kind_of(path)? {
        ArchiveKind::Zip => zip_entry_bytes(path, name, limit),
        ArchiveKind::Rar => rar_entry_bytes(path, name, limit),
        ArchiveKind::SevenZ | ArchiveKind::Tar | ArchiveKind::TarGz => None,
    }
}

/// Zip entry bytes for `name` (already in `normalize_name` form).
///
/// WHY index loop: matching compares `normalize_name(entry.name())` per entry; a raw-name lookup
/// would miss names whose separators/control chars `Listing` rewrote.
/// GOTCHA: after a raw-view name match, `by_index` failure (unsupported compression) returns
/// `None` for the whole call rather than trying later entries.
fn zip_entry_bytes(path: &Path, name: &str, limit: u64) -> Option<Vec<u8>> {
    let mut archive = zip::ZipArchive::new(File::open(path).ok()?).ok()?;

    for index in 0..archive.len() {
        // Raw view (same reason as `read_zip`): an entry with an unsupported compressor still
        // has a name, so its name can match before `by_index` tries to decode it.
        let found = archive
            .by_index_raw(index)
            .map(|entry| normalize_name(entry.name()).as_deref() == Some(name))
            .unwrap_or(false);

        if !found {
            continue;
        }

        // `Read::take(limit)` rather than trusting the declared size: the declared number can be
        // wrong, so the read itself is what is bounded (truncates, never allocates past limit).
        let entry = archive.by_index(index).ok()?;
        let mut bytes = Vec::new();
        entry.take(limit).read_to_end(&mut bytes).ok()?;

        return Some(bytes);
    }

    None
}

/// Rar entry bytes for `name` (already in `normalize_name` form).
///
/// Rar is walked, not indexed (`open_for_processing` + `read_header`/`skip`): solid archives
/// need preceding members processed to reach this one. CONTRACT: because `unrar` returns a whole
/// member rather than a stream, a member whose declared `unpacked_size > limit` returns `None`
/// (unlike `zip_entry_bytes`, which truncates).
fn rar_entry_bytes(path: &Path, name: &str, limit: u64) -> Option<Vec<u8>> {
    let mut archive = unrar::Archive::new(path).open_for_processing().ok()?;

    loop {
        let header = archive.read_header().ok()??;

        let (found, is_dir, declared) = {
            let entry = header.entry();

            (
                normalize_name(&entry.filename.to_string_lossy()).as_deref() == Some(name),
                entry.is_directory(),
                entry.unpacked_size,
            )
        };

        if found && !is_dir {
            if declared > limit {
                return None;
            }

            let (bytes, _) = header.read().ok()?;

            return Some(bytes);
        }

        archive = header.skip().ok()?;
    }
}

/// Insert an engine-produced `Listing` into `LISTINGS` under the same `ListingKey`
/// (path + modified + len) the in-app readers use, then trim the shared `Others` budget
/// (`src/others_cache.rs::trim`).
///
/// CONTRACT: later `listing_for` calls for this unchanged file hit the cache with no re-read;
/// after LRU/budget eviction `listing_for` returns `None` for engine-only formats (no fallback
/// reader). No-op if metadata or the cache lock fails.
pub(crate) fn remember_engine_listing(path: &Path, listing: Listing) {
    let Ok(metadata) = std::fs::metadata(path) else {
        return;
    };
    let key = ListingKey::of(path, &metadata);

    let Ok(mut cache) = LISTINGS.lock() else {
        return;
    };

    cache.insert(key, Arc::new(listing));
    drop(cache);

    crate::others_cache::trim();
}

/// Read a listing with the in-app reader `kind_of` picks; `None` for unknown kinds or reader
/// failure. Never launches a process.
fn read_listing(path: &Path, file_size: u64, cancel: Option<&AtomicBool>) -> Option<Listing> {
    match kind_of(path)? {
        ArchiveKind::Zip => read_zip(path, file_size, cancel),
        ArchiveKind::SevenZ => read_sevenz(path, file_size, cancel),
        ArchiveKind::Rar => read_rar(path, file_size, cancel),
        ArchiveKind::Tar => read_tar(path, file_size, cancel),
        ArchiveKind::TarGz => read_targz(path, file_size, cancel),
    }
}

/// Which archive kind `path` is, or `None` for anything not recognized.
///
/// ORDER: magic bytes first (`magic_kind` over the first `PROBE_BYTES`), extension/name second
/// (`extension_kind`). Magic wins so a `.jar` is a zip and a `.zip` holding 7z bytes is 7z; the
/// name is the fallback for files with no matching magic — self-extracting zip (`MZ` stub) and
/// tar without the `ustar` magic.
/// XREF: also called by `src/formats/native_formats.rs::archive_job` so routing and reader agree.
pub(crate) fn kind_of(path: &Path) -> Option<ArchiveKind> {
    if let Some(probe) = read_probe(path) {
        if let Some(kind) = magic_kind(&probe) {
            return Some(kind);
        }
    }

    extension_kind(path)
}

fn magic_kind(probe: &[u8]) -> Option<ArchiveKind> {
    if probe.starts_with(b"PK\x03\x04")
        || probe.starts_with(b"PK\x05\x06")
        || probe.starts_with(b"PK\x07\x08")
    {
        return Some(ArchiveKind::Zip);
    }
    if probe.starts_with(b"7z\xBC\xAF\x27\x1C") {
        return Some(ArchiveKind::SevenZ);
    }
    if probe.starts_with(b"Rar!\x1A\x07\x00") || probe.starts_with(b"Rar!\x1A\x07\x01\x00") {
        return Some(ArchiveKind::Rar);
    }
    if probe.starts_with(b"\x1F\x8B") {
        return Some(ArchiveKind::TarGz);
    }
    // Tar magic `ustar` sits at byte 257 of a >= 263-byte probe; the fixed offset (not a
    // substring search) is what keeps a file that merely contains the word from matching.
    if probe.len() >= 263 && &probe[257..262] == b"ustar" {
        return Some(ArchiveKind::Tar);
    }

    None
}

/// Extension/name fallback for `kind_of`: lowercase extension match, then `.tar.gz` suffix.
/// GOTCHA: no `cbr` arm — `.cbr` is recognized only by `Rar!` magic in `magic_kind`.
fn extension_kind(path: &Path) -> Option<ArchiveKind> {
    let extension = path
        .extension()
        .and_then(|extension| extension.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();

    match extension.as_str() {
        "zip" | "zipx" | "jar" | "apk" | "xpi" | "cbz" => Some(ArchiveKind::Zip),
        "7z" => Some(ArchiveKind::SevenZ),
        "rar" => Some(ArchiveKind::Rar),
        "tar" => Some(ArchiveKind::Tar),
        "tgz" => Some(ArchiveKind::TarGz),
        _ => {
            let name = path.file_name()?.to_str()?.to_ascii_lowercase();
            name.ends_with(".tar.gz").then_some(ArchiveKind::TarGz)
        }
    }
}

fn read_probe(path: &Path) -> Option<Vec<u8>> {
    let mut file = File::open(path).ok()?;
    let mut probe = vec![0u8; PROBE_BYTES];
    let mut filled = 0usize;

    while filled < probe.len() {
        match file.read(&mut probe[filled..]) {
            Ok(0) => break,
            Ok(read) => filled += read,
            Err(_) => return None,
        }
    }
    probe.truncate(filled);

    Some(probe)
}

/// Zip listing from the central directory (`zip::ZipArchive`), entries via the raw view
/// (`by_index_raw`, no decompression) and `normalize_name`; `encrypted`/`compressed_size` per
/// entry. GOTCHA: an index the raw view fails on is silently skipped (not marked `read_truncated`).
fn read_zip(path: &Path, file_size: u64, cancel: Option<&AtomicBool>) -> Option<Listing> {
    let file = File::open(path).ok()?;
    let mut archive = zip::ZipArchive::new(file).ok()?;
    let mut listing = Listing::new();
    listing.file_size = file_size;

    let count = archive.len();
    for index in 0..count {
        if listing.at_cap(cancel) {
            listing.scan_capped = true;
            break;
        }

        // Raw view: an entry packed with a compressor this build lacks still lists (a listing
        // never inflates).
        let Ok(entry) = archive.by_index_raw(index) else {
            continue;
        };

        let is_dir = entry.is_dir();
        let Some(name) = normalize_name(entry.name()) else {
            continue;
        };

        listing.push(
            name,
            entry.size(),
            Some(entry.compressed_size()),
            is_dir,
            entry.encrypted(),
        );
    }

    Some(listing)
}

/// 7z listing from the archive header block (`sevenz_rust2::Archive::open`).
/// CONTRACT: `PasswordRequired` -> `encrypted_headers` listing; other open error -> `None`.
/// GOTCHA: `encrypted` is archive-wide (any block coder is `SEVENZ_AES_METHOD`); 7z anti-items
/// (`is_anti_item`, deletions in update archives) are skipped; `packed` is always `None`.
fn read_sevenz(path: &Path, file_size: u64, cancel: Option<&AtomicBool>) -> Option<Listing> {
    let archive = match sevenz_rust2::Archive::open(path) {
        Ok(archive) => archive,
        Err(sevenz_rust2::Error::PasswordRequired) => {
            return Some(Listing::encrypted_headers(file_size))
        }
        Err(_) => return None,
    };

    let mut listing = Listing::new();
    listing.file_size = file_size;
    // 7z encrypts per block with AES and has no per-entry encrypted flag -> archive-wide check.
    let encrypted = archive.blocks.iter().any(|block| {
        block
            .coders
            .iter()
            .any(|coder| coder.encoder_method_id() == SEVENZ_AES_METHOD)
    });

    for entry in &archive.files {
        if listing.at_cap(cancel) {
            listing.scan_capped = true;
            break;
        }
        // An anti-item is a deletion an update archive carries, not a member.
        if entry.is_anti_item {
            continue;
        }
        let Some(name) = normalize_name(entry.name()) else {
            continue;
        };

        let is_dir = entry.is_directory();
        listing.push(
            name,
            if is_dir { 0 } else { entry.size() },
            None,
            is_dir,
            encrypted,
        );
    }

    Some(listing)
}

/// Rar listing from the header chain (`unrar::Archive::open_for_listing`), skipping member data;
/// `multi_volume |= header.is_split()`, `encrypted` per entry (`is_encrypted`).
/// CONTRACT: an enumeration error before any entry -> `None`; after >= 1 entry ->
/// `read_truncated = true` and the entries so far.
fn read_rar(path: &Path, file_size: u64, cancel: Option<&AtomicBool>) -> Option<Listing> {
    // Listing walks headers and skips member data: cost is the header chain regardless of
    // archive contents.
    let archive = unrar::Archive::new(path).open_for_listing().ok()?;
    let mut listing = Listing::new();
    listing.file_size = file_size;

    for header in archive {
        if listing.at_cap(cancel) {
            listing.scan_capped = true;
            break;
        }

        let header = match header {
            Ok(header) => header,
            Err(_) => {
                // Error before any entry: unanswerable (`None`), not an empty listing with a
                // caveat; after >= 1 entry: truncated caveat.
                if listing.entries.is_empty() {
                    return None;
                }
                listing.read_truncated = true;
                break;
            }
        };

        let Some(name) = normalize_name(&header.filename.to_string_lossy()) else {
            continue;
        };

        listing.multi_volume |= header.is_split();
        let is_dir = header.is_directory();
        listing.push(
            name,
            if is_dir { 0 } else { header.unpacked_size },
            None,
            is_dir,
            header.is_encrypted(),
        );
    }

    Some(listing)
}

/// Plain tar listing (`entries_with_seek`): skipping a member's data is a seek, not a read, so
/// the cost is the header blocks only.
fn read_tar(path: &Path, file_size: u64, cancel: Option<&AtomicBool>) -> Option<Listing> {
    let file = File::open(path).ok()?;
    collect_tar(
        tar::Archive::new(file).entries_with_seek(),
        file_size,
        cancel,
    )
}

/// Gzip-compressed tar listing: `GzDecoder` wrapped in `Read::take(MAX_INFLATED_BYTES)` so the
/// inflated stream is bounded (not seekable, must be walked sequentially).
fn read_targz(path: &Path, file_size: u64, cancel: Option<&AtomicBool>) -> Option<Listing> {
    let file = File::open(path).ok()?;
    let decoder = flate2::read::GzDecoder::new(file);
    let bounded = decoder.take(MAX_INFLATED_BYTES);
    collect_tar(tar::Archive::new(bounded).entries(), file_size, cancel)
}

/// Walk a tar entry iterator into a `Listing`.
/// CONTRACT: iterator creation error -> `None`; entry error before any entry -> `None`; after
/// >= 1 entry -> `read_truncated = true` and break.
fn collect_tar<R: Read>(
    entries: std::io::Result<tar::Entries<'_, R>>,
    file_size: u64,
    cancel: Option<&AtomicBool>,
) -> Option<Listing> {
    let mut listing = Listing::new();
    listing.file_size = file_size;

    let Ok(entries) = entries else {
        return None;
    };

    for entry in entries {
        if listing.at_cap(cancel) {
            listing.scan_capped = true;
            break;
        }

        let entry = match entry {
            Ok(entry) => entry,
            Err(_) => {
                if listing.entries.is_empty() {
                    return None;
                }
                listing.read_truncated = true;
                break;
            }
        };

        let is_dir = entry.header().entry_type().is_dir();
        let Some(name) = entry
            .path()
            .ok()
            .and_then(|path| normalize_name(&path.to_string_lossy()))
        else {
            continue;
        };

        listing.push(
            name,
            entry.header().size().unwrap_or(0),
            None,
            is_dir,
            false,
        );
    }

    Some(listing)
}

/// 7z AES coder method id (`06 F1 07 01`); presence in any block coder marks its members
/// encrypted (`read_sevenz`).
const SEVENZ_AES_METHOD: [u8; 4] = [0x06, 0xF1, 0x07, 0x01];

/// Canonical entry name: `/`-separated, single line, at most `MAX_NAME_CHARS` chars.
///
/// Transforms: `\0` dropped; `\` -> `/`; all `char::is_control` dropped (a newline would draw a
/// second row); up to `MAX_NAME_CHARS` chars; leading/trailing `/` trimmed; empty -> `None`.
/// CONTRACT: display name and `entry_bytes` lookup key; never interpreted as a filesystem path.
fn normalize_name(raw: &str) -> Option<String> {
    let mut name = String::with_capacity(raw.len().min(MAX_NAME_CHARS));
    for character in raw.chars().take(MAX_NAME_CHARS) {
        match character {
            '\0' => {}
            '\\' => name.push('/'),
            character if character.is_control() => {}
            character => name.push(character),
        }
    }

    let name = name.trim_matches('/');
    (!name.is_empty()).then(|| name.to_string())
}

// ---------------------------------------------------------------------- cache

#[derive(Clone, PartialEq, Eq, Hash)]
struct ListingKey {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
}

impl ListingKey {
    /// Cache key for `path`: path + mtime (`Option<SystemTime>`) + length, so a rewritten file
    /// misses and is read again.
    fn of(path: &Path, metadata: &std::fs::Metadata) -> Self {
        Self {
            path: path.to_path_buf(),
            modified: metadata.modified().ok(),
            len: metadata.len(),
        }
    }
}

/// `BoundedCache` (LRU, cap `LISTING_CACHE_MAX_ENTRIES`) shared by all in-app readers and the
/// engine path, so measure pass + render pass + later hovers of one unchanged file read it once;
/// bounded globally by `src/others_cache.rs::trim` via `listing_bytes_held`.
type ListingCache = crate::cache::BoundedCache<ListingKey, Arc<Listing>>;

static LISTINGS: Lazy<Mutex<ListingCache>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(LISTING_CACHE_MAX_ENTRIES)));

/// Estimated heap cost of one held listing for the shared `Others` budget: sum of entry name
/// bytes + `table_bytes(entries.len())` slots + `entries.len() * size_of::<ArchiveEntry>()`
/// (`src/others_cache.rs::held_bytes`; estimate, overcount evicts early).
fn bytes_of(listing: &Listing) -> usize {
    let names: usize = listing.entries.iter().map(|entry| entry.name.len()).sum();
    let table = crate::others_cache::table_bytes(listing.entries.len())
        + listing
            .entries
            .len()
            .saturating_mul(std::mem::size_of::<ArchiveEntry>());

    crate::others_cache::held_bytes(names, table, 0)
}

/// Sum of `bytes_of` over every held listing (`LISTINGS` lock taken and released inside); one
/// term of `src/others_cache.rs::trim`'s total.
pub(crate) fn listing_bytes_held() -> usize {
    LISTINGS
        .lock()
        .map(|cache| cache.iter_mru().map(|(_, listing)| bytes_of(listing)).sum())
        .unwrap_or(0)
}

/// Pop the LRU listing from `LISTINGS`, returning its `bytes_of` estimate (`None` if empty or
/// lock poisoned). Caller: `src/others_cache.rs::drop_one_from_each`.
/// CONTRACT: a window showing the listing keeps it through its `Arc`; only the cache entry goes.
pub(crate) fn drop_the_oldest_listing() -> Option<usize> {
    let mut cache = LISTINGS.lock().ok()?;
    let (_, listing) = cache.pop_lru()?;

    Some(bytes_of(&listing))
}

/// Empty `LISTINGS`. Called by `src/others_cache.rs::flush` from the away timer
/// (`src/app/away_flush.rs::flush_the_caches`) and pin detach
/// (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`); `Arc` holders keep any
/// listing currently on screen.
pub(crate) fn clear_listings() {
    if let Ok(mut cache) = LISTINGS.lock() {
        cache.clear();
    }
}

#[cfg(test)]
mod tests;
