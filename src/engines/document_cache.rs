//! On-disk page cache for rendered documents and developed images.
//!
//! Two bounded LRU folders under `temp_folder()`: `document` (pages from Microsoft Office
//! automation, LibreOffice, CLI Office converters, Calibre) bounded by `document_cache_mb`, and
//! `image` (pictures ImageMagick developed) bounded by `image_disk_cache_mb`. Kept across
//! restarts because rendering costs seconds while reading a page is cheap.
//!
//! Names: `<key>.pdf`, `<key>.png`, `<key>.bmp` (legacy) are pages; `<key>.none` is a refusal
//! mark. `key` = hash(path lowercased, engine name, file len, mtime); engine is part of the key
//! because engines render differently (`src/formats/office_formats.rs::page_engine`).
//! Engines in `is_office_engine` prefix the file name (`onlyoffice-<key>.pdf`); all others keep
//! the bare hash (`calibre`, `imagemagick`, `gridcraft`, `deckcraft`).
//!
//! WHY two folders: `FolderIndex::of` seeds a table from file names, and a hash cannot say
//! which budget a file was written under, so a shared folder would make both budgets
//! unenforceable across restarts.
//!
//! GOTCHA: LRU order lives only in memory (`FolderIndex` / `IndexEntry::last_used`); a restart
//! seeds it from file mtime (write time, not last read). Reads still `metadata`-stat the page
//! file to drop vanished entries; trims never walk the directory.

use crate::config::config::{
    sanitize_document_cache_mb, sanitize_image_disk_cache_mb, OfficeEngine,
    DEFAULT_DOCUMENT_CACHE_MB, DEFAULT_IMAGE_DISK_CACHE_MB,
};
use crate::readers::pdf_preview;
use crate::CONFIG;
use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::ffi::OsStr;
use std::hash::{Hash, Hasher};
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::{Duration, SystemTime};

/// File kind a page is kept as (the extension under the page key).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PageKind {
    /// PDF: hover first page or whole-document artifact (Microsoft Office export, LibreOffice /
    /// CLI-office / Calibre conversion); also the `-full` artifact a pin opens.
    Pdf,
    /// PNG raster: a slide export, a workbook's used-range picture
    /// (`src/engines/office_render/renderers.rs::write_png`), or a developed image in the image
    /// folder (`store_image`).
    Png,
    /// Legacy bitmap of a workbook's used range; no longer written — the picture is a PNG now
    /// (`copy_used_range_picture`/`write_png`) — but still read (`read_size`) and cleaned up by
    /// `write_page`, `forget_in` and `trim`. A leftover page keeps working until replaced or
    /// trimmed.
    Bmp,
}

impl PageKind {
    pub(crate) fn extension(self) -> &'static str {
        match self {
            Self::Pdf => "pdf",
            Self::Png => "png",
            Self::Bmp => "bmp",
        }
    }

    /// `PageKind` for an extension found in a folder listing; `None` for anything else
    /// (`FolderIndex::of`).
    fn from_extension(extension: &OsStr) -> Option<Self> {
        match extension.to_str()? {
            "pdf" => Some(Self::Pdf),
            "png" => Some(Self::Png),
            "bmp" => Some(Self::Bmp),
            _ => None,
        }
    }
}

/// Extension of a refusal mark (`<key>.none`): empty file written by `refuse` where a page
/// would have gone.
const REFUSED_SUFFIX: &str = "none";

/// Age after which a refusal mark stops answering (`refused` drops it).
/// UNIT: 120 s; same window as `src/engines/office_render/worker.rs::FAILURE_BACKOFF`.
///
/// WHY: a refusal can be transient (locked file, half-copied file, filter still installing), so
/// the mark only records that an engine would not draw the document then. `FolderIndex::of`
/// seeds the mark's `left` from file mtime after a restart; nothing refreshes it (a mark is
/// never read).
const REFUSAL_TTL: Duration = Duration::from_secs(120);

/// Capacity of the page-size memo (`SIZES`, an LRU `BoundedCache` keyed by page `key`).
/// Ceiling so a session hovering a whole folder cannot grow the memo without bound.
const SIZE_MEMO_MAX_ENTRIES: usize = 256;

/// A kept page on disk: its file path and the `PageKind` that file is.
#[derive(Clone, Debug)]
pub(crate) struct Page {
    pub(crate) path: PathBuf,
    pub(crate) kind: PageKind,
}

/// One entry of a folder table: a page, or a refusal mark.
enum IndexEntry {
    Page {
        kind: PageKind,
        bytes: u64,
        /// In-memory read stamp (updated by `page_in`); seeded from file mtime by `of`.
        last_used: SystemTime,
    },
    /// Refusal mark and when it was left (seeded from file mtime by `of`).
    Refused { left: SystemTime },
}

impl IndexEntry {
    /// Bytes this entry charges to the folder budget: the page file's size; a refusal mark is
    /// an empty file and costs 0 (never raises `total`, but still evicted by `trim`).
    fn bytes(&self) -> u64 {
        match self {
            Self::Page { bytes, .. } => *bytes,
            Self::Refused { .. } => 0,
        }
    }

    /// Sort key for `trim` eviction: page read time, or refusal mark write time.
    fn last_used(&self) -> SystemTime {
        match self {
            Self::Page { last_used, .. } => *last_used,
            Self::Refused { left } => *left,
        }
    }
}

/// In-memory table of one folder's entries, seeded once by `FolderIndex::of` (`with_index`).
///
/// INVARIANT: `entries` is the source of truth for key -> kind/size/last_used during the run;
/// disk is consulted only on seed (`of`), on `page_in`'s existence `metadata` check, and on
/// `remove_file`/`write_whole`/`refuse`.
/// Seeded `last_used`/`left` = file mtime (write time, not last read; read stamps exist only in
/// this process's table).
#[derive(Default)]
struct FolderIndex {
    entries: HashMap<String, IndexEntry>,
}

impl FolderIndex {
    /// Read a folder's entries from its file names (`<key>.<ext>`): `pdf`/`png`/`bmp` are pages,
    /// `none` is a refusal mark; anything else (e.g. `write_whole`'s `.writing` temp file) is
    /// ignored. Unreadable folder => empty table. `last_used`/`left` = file mtime.
    ///
    /// GOTCHA: if several kinds share one key (e.g. legacy `.bmp` beside `.png`), the last
    /// `read_dir` entry wins and directory order is unspecified; `write_page` deletes the other
    /// kinds to prevent this.
    fn of(folder: &Path) -> Self {
        let mut entries = HashMap::new();

        let Ok(read) = std::fs::read_dir(folder) else {
            return Self { entries };
        };

        for entry in read.flatten() {
            if !entry.file_type().is_ok_and(|kind| kind.is_file()) {
                continue;
            }

            let path = entry.path();
            let Some(key) = path.file_stem().and_then(OsStr::to_str) else {
                continue;
            };
            let Some(extension) = path.extension().and_then(OsStr::to_str) else {
                continue;
            };
            let Ok(metadata) = entry.metadata() else {
                continue;
            };

            let key = key.to_string();
            let left = metadata.modified().unwrap_or_else(|_| SystemTime::now());

            match PageKind::from_extension(OsStr::new(extension)) {
                Some(kind) => {
                    entries.insert(
                        key,
                        IndexEntry::Page {
                            kind,
                            bytes: metadata.len(),
                            last_used: left,
                        },
                    );
                }
                None if extension == REFUSED_SUFFIX => {
                    entries.insert(key, IndexEntry::Refused { left });
                }
                None => {}
            }
        }

        Self { entries }
    }
}

/// Per-folder tables keyed by folder path (lazily seeded by `with_index`).
///
/// WHY keyed by folder: a page key only names a file inside *that* folder; tests and the image
/// folder use separate folders (`prune_folder`), and entries from one must never answer another.
/// ORDER: a `HELD` or `SIZES` guard is never held across an `INDEX` lock (`prune` clones the
/// held key before calling `prune_folder`; `write_page` locks `SIZES` after `with_index`).
static INDEX: Lazy<Mutex<HashMap<PathBuf, FolderIndex>>> = Lazy::new(|| Mutex::new(HashMap::new()));

/// Drop every folder table (`INDEX`) and the size memo (`SIZES`); called by the away flush
/// (`src/app/away_flush.rs::flush_the_caches`). The next ask re-seeds a folder via
/// `FolderIndex::of` and re-reads page sizes from the page files. Refusal `.none` files on
/// disk stay and are re-seeded by `FolderIndex::of` (only `refuse` writes them).
pub(crate) fn clear_index() {
    if let Ok(mut indexes) = INDEX.lock() {
        indexes.clear();
        indexes.shrink_to_fit();
    }
    if let Ok(mut sizes) = SIZES.lock() {
        sizes.clear();
    }
}

/// Run `ask` against `folder`'s table, seeding it from disk on first use (`FolderIndex::of`).
/// Returns `None` if the `INDEX` mutex is poisoned.
fn with_index<T>(folder: &Path, ask: impl FnOnce(&mut FolderIndex) -> T) -> Option<T> {
    let mut indexes = INDEX.lock().ok()?;
    let index = indexes
        .entry(folder.to_path_buf())
        .or_insert_with(|| FolderIndex::of(folder));

    Some(ask(index))
}

/// Page-size memo keyed by page `key` (document + version + engine), bounded by
/// `SIZE_MEMO_MAX_ENTRIES`; per-key invalidation in `write_page`/`forget_in`, cleared by
/// `clear_index`.
static SIZES: Lazy<Mutex<crate::cache::BoundedCache<String, (u32, u32)>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(SIZE_MEMO_MAX_ENTRIES)));

/// `(page key, source path)` of the page stored for a hover and not yet drawn; `prune` passes
/// the key as `trim`'s `held` so a trim never evicts it (`store` -> `prune`).
///
/// The source path lets `hover_ended` release the entry knowing only the document, not the
/// engine (`key` hashes the engine name); `forget_in`/`refuse` release it by key
/// (`release_held`).
static HELD: Lazy<Mutex<Option<(String, PathBuf)>>> = Lazy::new(|| Mutex::new(None));

/// Clear `HELD` when `is_the_page(key, source)` matches. Callers pass a key comparison
/// (`forget_in`, `refuse`) or a source-path comparison (`hover_ended`), since a hover that ends
/// does not know which engine drew the page.
fn release_held(is_the_page: impl Fn(&str, &Path) -> bool) {
    if let Ok(mut held) = HELD.lock() {
        if held
            .as_ref()
            .is_some_and(|(key, source)| is_the_page(key, source))
        {
            *held = None;
        }
    }
}

/// This app's root folder under `%TEMP%` (`rust-hover-preview`).
///
/// Holds loose scratch files a render writes before reading them back (e.g.
/// `src/engines/office_render/renderers.rs::scratch_folder`) plus stale `condensed-*` files,
/// and, in subfolders, the caches (`document/`, `image/`, `calibre/`, `general/`, `bubble/`).
/// `discard_leftovers` clears loose files directly here at startup, never subfolders.
///
/// WHY temp: pages are pure cache — `page` re-renders on miss — so anything swept is re-created
/// on demand.
pub(crate) fn temp_folder() -> PathBuf {
    std::env::temp_dir().join("rust-hover-preview")
}

/// Root folder for rendered document pages: `temp_folder()/document` (non-test) or
/// `%TEMP%/rust-hover-preview-document-tests` (`#[cfg(test)]`).
///
/// `discard_leftovers` must not clear it: it only removes loose files under `temp_folder()`.
fn folder() -> Option<PathBuf> {
    // GOTCHA: one folder for the whole test process, separate from the app's `document` folder:
    // renders run on worker threads and must store into the folder the test reads. Tests that
    // trim use their own folder via `prune_folder`.
    #[cfg(test)]
    let root = std::env::temp_dir().join("rust-hover-preview-document-tests");
    #[cfg(not(test))]
    let root = temp_folder().join("document");

    Some(root)
}

/// Root folder for developed pictures (`store_image`): `temp_folder()/image` (non-test) or
/// `%TEMP%/rust-hover-preview-image-tests` (`#[cfg(test)]`), bounded by `image_disk_cache_mb`.
/// Separate from `folder()` because `FolderIndex::of` seeds from file names and a hash cannot
/// say which of two budgets a file belongs to.
fn image_folder() -> PathBuf {
    // Same test/app split as `folder()`, same reason.
    #[cfg(test)]
    let root = std::env::temp_dir().join("rust-hover-preview-image-tests");
    #[cfg(not(test))]
    let root = temp_folder().join("image");

    root
}

/// Image folder budget in bytes: `sanitize_image_disk_cache_mb(CONFIG.image_disk_cache_mb)` *
/// 1024 * 1024 (`DEFAULT_IMAGE_DISK_CACHE_MB` on lock poison). Read per call, never cached:
/// both `store_image` and `trim_image_now` must see a tray change immediately.
fn image_limit_bytes() -> u64 {
    CONFIG
        .lock()
        .map(|config| sanitize_image_disk_cache_mb(config.image_disk_cache_mb))
        .unwrap_or(DEFAULT_IMAGE_DISK_CACHE_MB) as u64
        * 1024
        * 1024
}

/// Cache key for the page of `source` drawn by `engine`: 16-hex SipHash of (lowercased path,
/// engine name, file length, mtime nanos) via `crate::cache::StableHasher`.
///
/// Engine names: `OfficeEngine::as_str` (`microsoft_office`, `libreoffice`, `onlyoffice`,
/// `wordcraft`, `gridcraft`, `deckcraft`), `calibre`
/// (`src/engines/calibre_render.rs::ENGINE_NAME`), `imagemagick`
/// (`src/engines/imagemagick_render.rs::ENGINE_NAME`), or a `whole_engine` name. Different
/// engines must never share a key: their pages differ.
///
/// Office names matched by `is_office_engine` are prefixed in the file name
/// (`onlyoffice-<hash>.pdf`); every other engine keeps the bare hash. Changing hashed fields or
/// order invalidates every existing page (`src/cache.rs` module GOTCHA).
fn key(source: &Path, engine: &str) -> String {
    let mut hasher = crate::cache::StableHasher::new();
    source.to_string_lossy().to_lowercase().hash(&mut hasher);
    engine.hash(&mut hasher);

    let metadata = std::fs::metadata(source).ok();
    metadata
        .as_ref()
        .map(|metadata| metadata.len())
        .hash(&mut hasher);
    metadata
        .and_then(|metadata| metadata.modified().ok())
        .and_then(|modified| modified.duration_since(SystemTime::UNIX_EPOCH).ok())
        .map(|since| since.as_nanos())
        .hash(&mut hasher);

    let hash = format!("{:016x}", hasher.finish());

    if is_office_engine(engine) {
        format!("{engine}-{hash}")
    } else {
        hash
    }
}

/// Engine name for a whole-document artifact: `engine` plus `-full`.
///
/// Ranged engines (`OfficeEngine::ranges_hover`: LibreOffice, WordCraft, GridCraft,
/// DeckCraft) and Microsoft Office's separate pin-demand export
/// (`src/engines/office_render/worker.rs::whole_key`) keep the hover's first page and the pin's
/// whole document as two artifacts of one version in one folder under one budget; the `-full`
/// suffix gives the whole one a separate key so neither is returned as the other. Non-ranged
/// engines never ask for this: ONLYOFFICE's single conversion is both hover page and whole
/// document (`src/engines/cli_office_render.rs::artifact_engine`), and Calibre has no whole
/// artifact.
pub(crate) fn whole_engine(engine: &str) -> String {
    format!("{engine}-full")
}

/// Whether `engine`'s pages embed the engine name in the file name (`key`): exactly the four
/// names `microsoft_office`, `libreoffice`, `onlyoffice`, `wordcraft`.
///
/// GOTCHA: `gridcraft` and `deckcraft` (ArtCraft CLIs, `OfficeEngine::as_str`) are not matched
/// here, so their pages keep the bare hash (still keyed by engine, so no collision); `artcraft`
/// is never used as a page key. Changing membership renames existing files on disk.
fn is_office_engine(engine: &str) -> bool {
    engine == OfficeEngine::MicrosoftOffice.as_str()
        || engine == OfficeEngine::LibreOffice.as_str()
        || engine == OfficeEngine::OnlyOffice.as_str()
        || engine == OfficeEngine::WordCraft.as_str()
}

fn path_of(folder: &Path, key: &str, kind: PageKind) -> PathBuf {
    folder.join(format!("{key}.{}", kind.extension()))
}

fn refused_path(folder: &Path, key: &str) -> PathBuf {
    folder.join(format!("{key}.{REFUSED_SUFFIX}"))
}

/// Kept page for this version of `source` under `engine`, if present and still on disk.
///
/// CONTRACT: a hit updates `last_used` in memory (no file write) and `metadata`-stats the file;
/// a missing file drops the entry and returns `None` so the document is rendered again (startup
/// housekeeping can race a hover; see `discard_leftovers`).
/// File contents are NOT validated here (no PDF parse): that is the drawing side's job on MTA
/// threads (`src/readers/office_preview.rs::usable_page`); callers here may be STA
/// (`src/engines/office_render/worker.rs`).
/// A refusal mark (`IndexEntry::Refused`) is not a page: `refused` answers for it.
pub(crate) fn page(source: &Path, engine: &str) -> Option<Page> {
    page_in(&folder()?, source, engine)
}

/// Page kept for this version of `source` in `image_folder()` (`page_in` on the image folder).
/// Used by `src/engines/imagemagick_render.rs::has_page`/`read_page`/`dimensions` so a picture
/// already on disk does not start the engine again.
pub(crate) fn image_page(source: &Path, engine: &str) -> Option<Page> {
    page_in(&image_folder(), source, engine)
}

/// Shared body of `page`/`image_page`: look up `key(source, engine)` in `folder`'s table, stamp
/// `last_used`, drop the entry if the file is gone. `None` on a missing/refused entry or a
/// poisoned `INDEX` lock.
fn page_in(folder: &Path, source: &Path, engine: &str) -> Option<Page> {
    let key = key(source, engine);

    with_index(folder, |index| {
        let IndexEntry::Page {
            kind, last_used, ..
        } = index.entries.get_mut(&key)?
        else {
            // A `Refused` mark is not a page; callers distinguish it with `refused` by name.
            return None;
        };

        let kind = *kind;
        *last_used = SystemTime::now();

        let path = path_of(folder, &key, kind);
        if std::fs::metadata(&path).is_err() {
            index.entries.remove(&key);
            return None;
        }

        Some(Page { path, kind })
    })
    .flatten()
}

/// Store a freshly drawn page into the document folder (replacing any kept page/refusal for
/// this key), hold it in `HELD` for the hover, then `prune()`.
pub(crate) fn store(source: &Path, engine: &str, kind: PageKind, bytes: &[u8]) -> Option<Page> {
    let folder = folder()?;
    let page = write_page(&folder, source, engine, kind, bytes)?;

    // Hold before `prune`: even at budget 0 this page must survive until the hover draws it;
    // released by `hover_ended`/`forget_in`/`refuse`.
    if let Ok(mut held) = HELD.lock() {
        *held = Some((key(source, engine), source.to_path_buf()));
    }

    prune();

    Some(page)
}

/// Store a developed picture in `image_folder()` within `image_disk_cache_mb` (`prune_folder`).
///
/// Not held in `HELD`: the hover's picture lives in
/// `src/engines/imagemagick_render.rs::LAST` until drawn, so evicting the disk page costs the
/// asking hover nothing; the page serves later hovers and the next run.
pub(crate) fn store_image(
    source: &Path,
    engine: &str,
    kind: PageKind,
    bytes: &[u8],
) -> Option<Page> {
    let folder = image_folder();
    let limit = image_limit_bytes();

    // Budget 0: write nothing rather than write-then-evict inside one hover; the in-memory
    // `Developed` picture answers the current hover.
    if limit == 0 {
        return None;
    }

    let page = write_page(&folder, source, engine, kind, bytes)?;
    prune_folder(&folder, limit, None);

    Some(page)
}

/// Write a page into `folder` (via `write_whole`), delete any other-kind file and refusal mark
/// for the same key, insert the table entry and drop the stale `SIZES` memo for the key.
/// Called by `store` (document folder, then held) and `store_image` (image folder, then
/// trimmed).
fn write_page(
    folder: &Path,
    source: &Path,
    engine: &str,
    kind: PageKind,
    bytes: &[u8],
) -> Option<Page> {
    std::fs::create_dir_all(folder).ok()?;

    let key = key(source, engine);

    // Delete every kind and the refusal mark for this key first: a leftover of another kind
    // would otherwise be seeded as a second entry by `FolderIndex::of` next run (last `read_dir`
    // entry wins).
    for other in [PageKind::Pdf, PageKind::Png, PageKind::Bmp] {
        let _ = std::fs::remove_file(path_of(folder, &key, other));
    }
    let _ = std::fs::remove_file(refused_path(folder, &key));

    let path = path_of(folder, &key, kind);
    write_whole(&path, bytes)?;

    with_index(folder, |index| {
        index.entries.insert(
            key.clone(),
            IndexEntry::Page {
                kind,
                bytes: bytes.len() as u64,
                last_used: SystemTime::now(),
            },
        );
    });

    // Drop the memo: the same key (same source version) can hold a page re-exported at another
    // width/size (e.g. a slide rendered for a wider display), so the memoized size is stale.
    if let Ok(mut sizes) = SIZES.lock() {
        sizes.remove(&key);
    }

    Some(Page { path, kind })
}

/// Write `bytes` to `<path>.writing`, then rename onto `path` (replaces an existing file on
/// Windows). A run killed mid-write leaves only a `.writing` file, ignored by `FolderIndex::of`,
/// never a half-written page under the real name.
///
/// GOTCHA: `.writing` comes from `Path::with_extension`, so the page key must not contain a dot
/// (keys are hex or `<engine>-<hex>`).
fn write_whole(path: &Path, bytes: &[u8]) -> Option<()> {
    let writing = path.with_extension("writing");
    std::fs::write(&writing, bytes).ok()?;
    std::fs::rename(&writing, path).ok()?;

    Some(())
}

/// Drop the kept page for this version of `source` under `engine`: page files, table entry,
/// `SIZES` memo and `HELD` by key. Used when a page cannot be drawn (truncated/corrupt) so the
/// document is rendered again instead of showing nothing.
/// Does not remove a `<key>.none` refusal mark (only `write_page`/`refuse` overwrite it).
pub(crate) fn forget(source: &Path, engine: &str) {
    let Some(folder) = folder() else {
        return;
    };

    forget_in(&folder, source, engine);
}

/// `forget` for the image folder (`forget_in(&image_folder(), ..)`): used by
/// `src/engines/imagemagick_render.rs::forget_page`/`dimensions` when a stored picture cannot
/// be read.
pub(crate) fn forget_image(source: &Path, engine: &str) {
    forget_in(&image_folder(), source, engine);
}

/// Remove all page-kind files for `key(source, engine)` in `folder`, drop the table entry and the
/// `SIZES` memo, and release `HELD` if it holds this key. Leaves a `.none` mark untouched.
fn forget_in(folder: &Path, source: &Path, engine: &str) {
    let key = key(source, engine);

    for kind in [PageKind::Pdf, PageKind::Png, PageKind::Bmp] {
        let _ = std::fs::remove_file(path_of(folder, &key, kind));
    }

    with_index(folder, |index| {
        index.entries.remove(&key);
    });

    if let Ok(mut sizes) = SIZES.lock() {
        sizes.remove(&key);
    }
    release_held(|held, _| held == key);
}

/// Write an empty `<key>.none` refusal mark (creating the folder if needed), insert/replace the
/// `Refused { left: now }` entry, release `HELD` for this key, then `prune()`.
///
/// GOTCHA: does not delete page files under this key; if one exists, `FolderIndex::of` next run
/// seeds whichever `read_dir` entry wins (see `write_page`).
pub(crate) fn refuse(source: &Path, engine: &str) {
    let Some(folder) = folder() else {
        return;
    };
    if std::fs::create_dir_all(&folder).is_err() {
        return;
    }

    let key = key(source, engine);
    let _ = std::fs::write(refused_path(&folder, &key), b"");

    with_index(&folder, |index| {
        index.entries.insert(
            key.clone(),
            IndexEntry::Refused {
                left: SystemTime::now(),
            },
        );
    });

    release_held(|held, _| held == key);

    prune();
}

/// Whether a live (age < `REFUSAL_TTL`) refusal mark exists for this version of `source` under
/// `engine`.
///
/// CONTRACT: a stale mark is dropped here (memory entry + `.none` file removed) and answers
/// `false`, so the document is asked about again; a live mark answers `true` without touching
/// its file/mtime. `false` on missing folder, non-`Refused` entry or poisoned lock.
pub(crate) fn refused(source: &Path, engine: &str) -> bool {
    let Some(folder) = folder() else {
        return false;
    };

    let key = key(source, engine);

    with_index(&folder, |index| match index.entries.get(&key) {
        Some(IndexEntry::Refused { left }) => {
            if SystemTime::now()
                .duration_since(*left)
                .is_ok_and(|age| age < REFUSAL_TTL)
            {
                return true;
            }

            // Stale mark: the ask itself proves it aged out, so drop it now (memory + disk)
            // rather than waiting for a trim.
            index.entries.remove(&key);
            let _ = std::fs::remove_file(refused_path(&folder, &key));

            false
        }
        _ => false,
    })
    .unwrap_or(false)
}

/// Hover for `source` ended: release `HELD` when its source path equals `source` (whichever
/// engine drew it — the caller does not know which engine was asked), then `prune()` so at
/// budget 0 the page goes now. Caller: `src/engines/office_render/worker.rs::hover_ended`
/// (invoked from the preview event loop).
pub(crate) fn hover_ended(source: &Path) {
    release_held(|_, held| held == source);

    prune();
}

/// `prune()` now with the current `document_cache_mb`; called from `trim_caches`
/// (`src/ui/preview_window/requests.rs`) when the tray changes a budget, so over-budget pages
/// go immediately instead of at the next store.
pub(crate) fn trim_now() {
    prune();
}

/// `prune_folder(&image_folder(), image_limit_bytes(), None)`: `trim_now` for the image folder,
/// called from `src/ui/preview_window/requests.rs::trim_caches`. Passes no held key (nothing is
/// ever held in that folder).
pub(crate) fn trim_image_now() {
    prune_folder(&image_folder(), image_limit_bytes(), None);
}

/// Pixel size of the page kept for this version of `source` under `engine`, from the document
/// folder. Read from the page file once (`read_size`) and memoized in `SIZES` by page `key`.
/// Callers: preview layout, and `src/engines/office_render/worker.rs::page_is_narrower_than`.
///
/// Memo key is the page key (source path/version + engine), not the page file's identity: the
/// page file's mtime is its write time, not a source version (`FolderIndex` tracks reads only
/// in memory).
pub(crate) fn size(source: &Path, engine: &str) -> Option<(u32, u32)> {
    size_in(&folder()?, source, engine)
}

/// `size` for the image folder (`size_in(&image_folder(), ..)`); caller
/// `src/engines/imagemagick_render.rs::dimensions`.
pub(crate) fn size_image(source: &Path, engine: &str) -> Option<(u32, u32)> {
    size_in(&image_folder(), source, engine)
}

/// Shared body of `size`/`size_image`: memo hit, else `page_in` + `read_size` + memo insert.
fn size_in(folder: &Path, source: &Path, engine: &str) -> Option<(u32, u32)> {
    let key = key(source, engine);

    if let Ok(mut sizes) = SIZES.lock() {
        if let Some(size) = sizes.get(&key) {
            return Some(*size);
        }
    }

    let size = read_size(&page_in(folder, source, engine)?)?;
    if let Ok(mut sizes) = SIZES.lock() {
        sizes.insert(key, size);
    }

    Some(size)
}

/// Pixel dimensions read from a kept page file: PDF via `pdf_preview::page_dimensions`;
/// PNG/BMP via `image::ImageReader::into_dimensions` (header only, no pixel decode).
fn read_size(page: &Page) -> Option<(u32, u32)> {
    match page.kind {
        PageKind::Pdf => pdf_preview::page_dimensions(&page.path),
        // Header-only decode: slide PNG, workbook picture PNG, or legacy workbook `.bmp`.
        PageKind::Png | PageKind::Bmp => image::ImageReader::open(&page.path)
            .ok()?
            .with_guessed_format()
            .ok()?
            .into_dimensions()
            .ok(),
    }
}

impl FolderIndex {
    /// Evict entries until the folder's charged bytes fit `limit`, oldest `last_used` first.
    ///
    /// Order is `IndexEntry::last_used` (page read time, refusal mark write time). `held` (the
    /// hover's pending page key from `prune`) is never evicted; at `limit == 0` it is the only
    /// entry left (nothing kept between hovers, current hover still shown).
    ///
    /// Refusal marks cost 0 bytes (`IndexEntry::bytes`) so they never raise `total`, but once
    /// `total > limit` the LRU pass still removes them when their turn comes. A page whose
    /// `remove_file` fails is re-inserted so a later trim retries it.
    ///
    /// WHY no directory walk: trim runs on the thread ending a hover (`hover_ended`); it evicts
    /// only what the table knows (seeded by `of`, updated by `write_page`/`refuse`/`page_in`).
    fn trim(&mut self, folder: &Path, limit: u64, held: Option<&str>) {
        let mut total: u64 = self.entries.values().map(IndexEntry::bytes).sum();
        if total <= limit {
            return;
        }

        let mut pages: Vec<(SystemTime, String)> = self
            .entries
            .iter()
            .filter(|(key, _)| held != Some(key.as_str()))
            .map(|(key, entry)| (entry.last_used(), key.clone()))
            .collect();

        pages.sort_by_key(|(last_used, _)| *last_used);

        for (_, key) in pages {
            if total <= limit {
                break;
            }

            let Some(entry) = self.entries.remove(&key) else {
                continue;
            };

            let path = match entry {
                IndexEntry::Page { kind, .. } => path_of(folder, &key, kind),
                IndexEntry::Refused { .. } => refused_path(folder, &key),
            };

            // Remove failed (locked, or file already gone): re-insert the entry so its bytes stay
            // charged until a later trim succeeds.
            if std::fs::remove_file(&path).is_ok() {
                total = total.saturating_sub(entry.bytes());
            } else {
                self.entries.insert(key, entry);
            }
        }
    }
}

/// `prune_folder(folder(), document_cache_mb bytes, held key)`.
///
/// Budget = `sanitize_document_cache_mb(CONFIG.document_cache_mb)` * 1024 * 1024
/// (`DEFAULT_DOCUMENT_CACHE_MB` on lock poison), read per call. `HELD` is cloned into a plain
/// key before `prune_folder` locks `INDEX` (lock ORDER: no `HELD` guard held across `INDEX`).
/// Budget 0 keeps only the held hover page until `hover_ended` releases it.
fn prune() {
    let limit = CONFIG
        .lock()
        .map(|config| sanitize_document_cache_mb(config.document_cache_mb))
        .unwrap_or(DEFAULT_DOCUMENT_CACHE_MB) as u64
        * 1024
        * 1024;

    let held = HELD.lock().ok().and_then(|held| held.clone());

    if let Some(folder) = folder() {
        prune_folder(&folder, limit, held.as_ref().map(|(key, _)| key.as_str()));
    }
}

/// Run `FolderIndex::trim` on `folder` with `limit` bytes and an optional `held` key. Used for the
/// image folder (`store_image`, `trim_image_now`), the document folder (`prune`), and tests'
/// own folders. First use seeds the table from disk (`with_index` -> `FolderIndex::of`).
fn prune_folder(folder: &Path, limit: u64, held: Option<&str>) {
    with_index(folder, |index| index.trim(folder, limit, held));
}

/// Startup housekeeping: delete loose files directly under `temp_folder()` (renders' scratch
/// files, stale `condensed-*` copies) and call each engine's leftover-stage sweep; subfolders
/// (`document/`, `image/`, `calibre/`, `general/`, `bubble/`) are left alone.
///
/// WHY safe to race the first hover: `page_in` `metadata`-stats a page before returning it and
/// drops missing entries (`src/main.rs` housekeeping comment), so a swept page is re-rendered.
/// Folders older builds cached in are removed once by the installer's `preinstall-section`
/// (`Cargo.toml`), not on every start.
pub(crate) fn discard_leftovers() {
    if let Ok(entries) = std::fs::read_dir(temp_folder()) {
        for entry in entries.flatten() {
            if entry
                .file_type()
                .map(|kind| kind.is_file())
                .unwrap_or(false)
            {
                let _ = std::fs::remove_file(entry.path());
            }
        }
    }

    // Engine stage trees live under each engine's workspace (`workspace()/stage`), not in temp;
    // both sweeps no-op while their `CONVERTING` lock is held (a conversion in progress). Runs
    // on the startup housekeeping thread (`src/main.rs`).
    crate::engines::libreoffice_render::discard_a_leftover_stage();
    crate::engines::cli_office_render::discard_a_leftover_stage();
}

#[cfg(test)]
mod tests;
