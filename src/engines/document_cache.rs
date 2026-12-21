//! The page a document's engine drew, kept on disk.
//!
//! Three engines draw pages for this app — Microsoft Office, driven through automation, the
//! LibreOffice beside it, and the ebook engine that converts a book no reader here opens — and all
//! of them are asked the same question: has a page been drawn for this version of this document, by
//! this engine? The answer is the page itself, and it is kept here rather than in memory because
//! producing one costs far more than reading one back: an Office start and an export, a conversion
//! of one to three seconds, or an ebook converted at the length of the book, against a read of a
//! file a few hundred kilobytes long. What is kept is worth keeping across a restart for the same
//! reason, which is why it is a folder rather than a structure that goes when the process does.
//!
//! Everything about a page is in its name. `<key>.pdf`, `<key>.png` and `<key>.bmp` are the
//! pages the engines produce — a Word or Excel export and a conversion are PDFs, a slide is a
//! PNG, a workbook whose Excel cannot export a page at all is a picture of its used range, and a
//! book is a PDF too — and `<key>.none` is the mark an engine leaves for a document it would not
//! draw. An Office engine's key carries the engine's own name in front of the hash
//! (`onlyoffice-<key>.pdf`), so which engine drew a kept page can be read off the folder;
//! the other engines' pages keep the bare hash (see `key`).
//!
//! The key is the document, the version of it, and the engine that drew it. The engine is
//! part of it because the two do not draw the same page: LibreOffice's rendering of a `.docx`
//! is not Word's, so a page one engine drew is never handed back as the other's work when the
//! choice between them changes (see `office_formats::page_engine`) — and neither of them is the
//! page the ebook engine writes for a book, which is a third name again.
//!
//! What is kept is bounded by `document_cache_mb`, least recently used first — and "used" is
//! what this process remembers reading, kept in a table beside the pages rather than written
//! onto them. A page's file used to carry its own last-read stamp, which cost a write to the
//! volume for every read of every page and a walk of the folder to find the oldest one; the
//! table is read off the folder once, when a run first asks it anything, and after that neither
//! a read nor a trim is a question for the disk (see `with_index` and `prune`).
//!
//! Two folders are kept this way, a table each. The one the documents' pages are kept in is
//! bounded by `document_cache_mb`; the one beside it holds the pictures an image-developing
//! engine developed a file into, and is bounded by `image_disk_cache_mb` (see `image_folder`).
//! They are folders of their own rather than one shared folder because a run seeds its table
//! from the names a folder holds, and a page's name is a hash that cannot say which budget the
//! file under it was written under — two budgets in one folder would each be unenforceable
//! across a restart.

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

/// Which of the files a page can be kept as.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum PageKind {
    /// A one-page PDF, which the PDF renderer draws: what Word and Excel export, and what the
    /// engine beside Office writes for every document it converts.
    Pdf,
    /// A PNG of the first slide.
    Png,
    /// A bitmap of a workbook's used range, for a machine whose Excel cannot export a page at
    /// all (see `office_render::render_excel`).
    ///
    /// It is not written any more — the picture is a PNG now — but it is still read and still
    /// cleared away: a page a run before this one left keeps working until a new one replaces it
    /// or a trim gives it up, and `store` and `forget` still remove the file under this name.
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

    /// The kind a name names, for the sizes `prune` reads a folder by.
    fn from_extension(extension: &OsStr) -> Option<Self> {
        match extension.to_str()? {
            "pdf" => Some(Self::Pdf),
            "png" => Some(Self::Png),
            "bmp" => Some(Self::Bmp),
            _ => None,
        }
    }
}

/// The suffix the mark an engine leaves for a document it would not draw carries, where a page
/// would have been put.
const REFUSED_SUFFIX: &str = "none";

/// How long a document an engine would not draw is left alone.
///
/// A mark kept for good would be a lie about a document that is only undrawable for now — one
/// that was locked, or half-copied, or read while an engine was still installing a filter — so
/// what it holds is that the engine would not draw it *then*. It is the same two minutes the
/// render tier leaves a document it failed on (see `office_render`), and it is the mark's own
/// timestamp rather than a clock written down: a refusal is the one thing here that is not
/// read, so its file is the one timestamp a hit never touches.
const REFUSAL_TTL: Duration = Duration::from_secs(120);

/// How many pages' sizes are remembered at once. A size is a pair of numbers and nothing else,
/// so the number is high and what it costs is nothing; it is a ceiling so that a session spent
/// hovering every document in a folder cannot grow the table without end.
const SIZE_MEMO_MAX_ENTRIES: usize = 256;

/// A page that is there: the file it is kept as, and which of the files it is.
#[derive(Clone, Debug)]
pub(crate) struct Page {
    pub(crate) path: PathBuf,
    pub(crate) kind: PageKind,
}

/// One page a folder holds, or the mark an engine left for a document it would not draw.
enum IndexEntry {
    Page {
        kind: PageKind,
        bytes: u64,
        /// When the page was last read, on this table's clock.
        last_used: SystemTime,
    },
    /// A mark left for a document an engine would not draw, and when it was left.
    Refused { left: SystemTime },
}

impl IndexEntry {
    /// What this entry costs the budget: the page's own size, and nothing for a mark — an empty
    /// file is nothing to give up.
    fn bytes(&self) -> u64 {
        match self {
            Self::Page { bytes, .. } => *bytes,
            Self::Refused { .. } => 0,
        }
    }

    /// When this entry was last read, which is the order a trim gives pages up in: a page by
    /// when it was read, and a mark by when it was left.
    fn last_used(&self) -> SystemTime {
        match self {
            Self::Page { last_used, .. } => *last_used,
            Self::Refused { left } => *left,
        }
    }
}

/// The pages one folder holds, as this run knows them.
///
/// A page's file is the page; this is the reading of the folder — which key it holds, which of
/// the files it is kept as, how large it is, and when it was last read — kept so that what a
/// hover asks about a page is a lookup rather than a question for the disk. The folder is read
/// once, when the table is first asked for: what a run before this one left there is the same
/// cache, and the timestamps its files carry are all that is known about when they were last
/// used (see `of`).
#[derive(Default)]
struct FolderIndex {
    entries: HashMap<String, IndexEntry>,
}

impl FolderIndex {
    /// The pages a folder already holds, read off the names its files carry.
    ///
    /// A file is one of the pages because of what it is called: `<key>.pdf`, `<key>.png` and
    /// `<key>.bmp` are pages, and `<key>.none` is a mark for a document an engine would not
    /// draw. Anything else in the folder — half a page under a `.writing` name, a file of some
    /// other kind — is not a page and is left alone (see `write_whole`).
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

/// The index of every folder this run has been asked about.
///
/// Per folder rather than one table, because a name in it means a file in *that* folder: the
/// pages are kept in one folder and a test names one of its own, and what is read from one is
/// not a page of the other (see `prune_folder`).
static INDEX: Lazy<Mutex<HashMap<PathBuf, FolderIndex>>> = Lazy::new(|| Mutex::new(HashMap::new()));

/// Give this run's reading of the page folders and the sizes remembered for its pages back, which
/// is what the away timer asks for (see `app::away_flush`): each folder is read again the next time
/// a page is asked of it, and each page's size is read from its file again.
pub(crate) fn clear_index() {
    if let Ok(mut indexes) = INDEX.lock() {
        indexes.clear();
        indexes.shrink_to_fit();
    }
    if let Ok(mut sizes) = SIZES.lock() {
        sizes.clear();
    }
}

/// Ask the index of `folder`, reading the folder itself the first time it is asked anything.
fn with_index<T>(folder: &Path, ask: impl FnOnce(&mut FolderIndex) -> T) -> Option<T> {
    let mut indexes = INDEX.lock().ok()?;
    let index = indexes
        .entry(folder.to_path_buf())
        .or_insert_with(|| FolderIndex::of(folder));

    Some(ask(index))
}

/// A page's own size, remembered by the document it was drawn from.
static SIZES: Lazy<Mutex<crate::cache::BoundedCache<String, (u32, u32)>>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(SIZE_MEMO_MAX_ENTRIES)));

/// The page a hover is waiting for: the one stored a moment ago and not drawn yet, and the one
/// page a trim never gives up (see `prune`). It is held with the document it was drawn from, which
/// is what lets a hover that ends say which page to release without knowing which engine drew it
/// (see `hover_ended`).
static HELD: Lazy<Mutex<Option<(String, PathBuf)>>> = Lazy::new(|| Mutex::new(None));

/// Let go of the page a hover was waiting for, where the caller's own question says it is that page.
///
/// One helper for the three callers that release it, because what is held is a pair of things and
/// what each of them knows differs: a page given up is asked about by its own name, while a hover
/// that has ended knows the document it was drawn from and not the engine that drew it (see
/// `hover_ended`).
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

/// The app's own folder under the temp folder: where a render writes the file an engine can
/// only answer with, and where the pages are kept beside it.
///
/// A page is a cache and nothing else — a document whose page has gone is drawn again the next
/// time it is hovered — so what is kept is allowed to be *gone* without anything having to
/// notice, and the folder this app is given for files of that kind is the temp folder.
pub(crate) fn temp_folder() -> PathBuf {
    std::env::temp_dir().join("rust-hover-preview")
}

/// The folder the pages are kept in.
///
/// The one thing that must not clear it is this app's own start: what a run before this one
/// left behind in the temp folder is cleaned there, and the pages are not that (see
/// `discard_leftovers`).
fn folder() -> Option<PathBuf> {
    // What a test writes is kept apart from what the app writes, and the folder is one folder for
    // the whole test process: a probe whose render runs on a thread of its own has to see the page
    // the thread that asked for it kept. What a test gives up it gives up in a folder of its own,
    // named by the test rather than by the process (see `prune_folder`).
    #[cfg(test)]
    let root = std::env::temp_dir().join("rust-hover-preview-document-tests");
    #[cfg(not(test))]
    let root = temp_folder().join("document");

    Some(root)
}

/// The folder the pictures an image-developing engine developed are kept in.
///
/// A folder of its own beside the documents' one rather than a share of it: what a run reads a
/// folder by is the names its files carry, and a page's name is a hash that says nothing about
/// which budget it was written under, so two budgets in one folder would each be unenforceable
/// across a restart (see `image_disk_cache_mb`).
fn image_folder() -> PathBuf {
    // The same split the documents' folder makes, and for the same reason: what a test writes is
    // kept where the thread that asked for it can find it, and never in the folder the app writes.
    #[cfg(test)]
    let root = std::env::temp_dir().join("rust-hover-preview-image-tests");
    #[cfg(not(test))]
    let root = temp_folder().join("image");

    root
}

/// The budget the image folder is kept within, read from the configuration each time rather than
/// captured: the tray can change it at any moment, and the next picture stored and the next trim
/// both ask for it again.
fn image_limit_bytes() -> u64 {
    CONFIG
        .lock()
        .map(|config| sanitize_image_disk_cache_mb(config.image_disk_cache_mb))
        .unwrap_or(DEFAULT_IMAGE_DISK_CACHE_MB) as u64
        * 1024
        * 1024
}

/// The name the page drawn for this version of this document by this engine is kept under.
///
/// The engine is named by the name it writes its own setting under — `microsoft_office`,
/// `libreoffice`, `onlyoffice`, `wordcraft`, or the ebook engine's own — because it is the
/// engine's identity rather than its kind: a name is what goes into the key, and two engines
/// that draw the same document draw different pages. An Office engine's pages carry that name
/// in the file name itself (`onlyoffice-<key>.pdf`), so the folder a page is kept in says
/// which engine drew it at a glance; every other engine's pages keep the bare hash. Either
/// way the name is the document, its version and its engine, and a page kept under another
/// engine's name is simply not found here (see `page`).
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

/// The engine name a whole-document artifact is kept under, for an engine that keeps
/// its hover's first page and its whole document apart (see `cli_office_render`,
/// `libreoffice_render`, and Microsoft Office's Word/PowerPoint whole export).
///
/// The name is the engine's own with `-full` added, which is part of the key the same way
/// the engine is: the hover's one page and the whole document are two artifacts of one
/// version of one document, kept side by side in the one folder and counted against the
/// one budget, and neither is ever handed back as the other. An engine with no ranged
/// hover keeps the one artifact under its own name and never asks for this one (ONLYOFFICE's
/// one conversion and the book engine).
pub(crate) fn whole_engine(engine: &str) -> String {
    format!("{engine}-full")
}

/// Whether `engine` is one of the four Office engines, whose pages carry the engine's name
/// in their file name (see `key`).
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

/// The page kept for this version of this document, if there is one.
///
/// Reading a page is what using it is: it is stamped as read in the table the budget is trimmed
/// by, which is a write to a number in memory rather than to the file (see `FolderIndex`).
///
/// What the file *is* is not asked here. Whether a page can actually be read out of one is a
/// question for the side that draws it — a side whose threads are multithreaded apartments and
/// may talk to the PDF engine — and this is asked from threads that are not (see
/// `office_preview`). What is asked of the disk is whether the file is still there: the table
/// answers with the page a previous read found, and one something else has taken away is
/// dropped here so that the document is drawn again rather than hovered into nothing.
pub(crate) fn page(source: &Path, engine: &str) -> Option<Page> {
    page_in(&folder()?, source, engine)
}

/// The page kept for this version of this file in the image folder, if there is one.
///
/// It is the question above asked of the folder the developed pictures are kept in rather than
/// the documents' one, and it is what the image tier's own due question is answered by: a hover
/// that has a picture to read is one the engine is not started for again.
pub(crate) fn image_page(source: &Path, engine: &str) -> Option<Page> {
    page_in(&image_folder(), source, engine)
}

/// The page kept for this version of this document in the folder the caller names, which is the
/// documents' own for every page an engine drew and the image folder for the one an image is
/// developed into.
fn page_in(folder: &Path, source: &Path, engine: &str) -> Option<Page> {
    let key = key(source, engine);

    with_index(folder, |index| {
        let IndexEntry::Page {
            kind, last_used, ..
        } = index.entries.get_mut(&key)?
        else {
            // A document an engine would not draw has no page here, which is the same answer as
            // no page at all: what separates the two is asked for by name (see `refused`).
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

/// Keep a page an engine has just drawn, replacing whatever was kept for the same version of
/// the same document, and hold it for the hover that asked.
pub(crate) fn store(source: &Path, engine: &str, kind: PageKind, bytes: &[u8]) -> Option<Page> {
    let folder = folder()?;
    let page = write_page(&folder, source, engine, kind, bytes)?;

    // The page just drawn is the one a hover is waiting for, so it is held whatever the budget
    // says: giving it up here would leave the spinner with nothing to replace it. It is
    // released when that hover ends.
    if let Ok(mut held) = HELD.lock() {
        *held = Some((key(source, engine), source.to_path_buf()));
    }

    prune();

    Some(page)
}

/// Keep the picture an image-developing engine has just developed, in the folder those pictures
/// are kept in and within that folder's own budget.
///
/// Nothing is held here, and nothing needs to be: the picture is in the engine's own hand until
/// the hover that asked for it draws it, so a page given up before then costs that hover nothing.
/// What the page is for is the hovers after it and the next run.
pub(crate) fn store_image(
    source: &Path,
    engine: &str,
    kind: PageKind,
    bytes: &[u8],
) -> Option<Page> {
    let folder = image_folder();
    let limit = image_limit_bytes();

    // At a budget of nothing no page is written at all, rather than written and given up inside
    // the same hover: that size means there is nothing kept between hovers, and the picture in
    // the engine's hand is what answers the hover that asked.
    if limit == 0 {
        return None;
    }

    let page = write_page(&folder, source, engine, kind, bytes)?;
    prune_folder(&folder, limit, None);

    Some(page)
}

/// Write a page into `folder` and take it into that folder's table, replacing whatever was kept
/// for the same version of the same document. Which folder a page goes into is the caller's
/// question — `store` is the pages an engine drew, `store_image` the picture an image converter
/// developed — and what the two do differently is what happens to the page afterwards rather
/// than how it is written.
fn write_page(
    folder: &Path,
    source: &Path,
    engine: &str,
    kind: PageKind,
    bytes: &[u8],
) -> Option<Page> {
    std::fs::create_dir_all(folder).ok()?;

    let key = key(source, engine);

    // Whatever was kept under this name is not the page any more: this render drew over it, and
    // a page of another kind left beside it would be found first (see `page`).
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

    // A size remembered for the page this one replaces is not this page's size: what the
    // document's own file has not changed about is the page, and a slide re-exported at another
    // width is exactly that.
    if let Ok(mut sizes) = SIZES.lock() {
        sizes.remove(&key);
    }

    Some(Page { path, kind })
}

/// Write a file whole, under a name nothing reads until it is complete: a run ended inside the
/// write leaves half a page under a name of its own rather than a page a reader would open and
/// draw from.
fn write_whole(path: &Path, bytes: &[u8]) -> Option<()> {
    let writing = path.with_extension("writing");
    std::fs::write(&writing, bytes).ok()?;
    std::fs::rename(&writing, path).ok()?;

    Some(())
}

/// Give up the page kept for this version of this document: bytes that cannot be drawn — one a
/// render cut short, or one something else corrupted — are not a page, and what this gets is
/// the document drawn again rather than a preview that blinks away every time it is hovered.
pub(crate) fn forget(source: &Path, engine: &str) {
    let Some(folder) = folder() else {
        return;
    };

    forget_in(&folder, source, engine);
}

/// Give up the page kept for this version of this file in the image folder, for the reason the
/// function above gives up a document's page: a page that cannot be read is not a page, and what
/// this gets is the picture developed again rather than a hover that shows nothing.
pub(crate) fn forget_image(source: &Path, engine: &str) {
    forget_in(&image_folder(), source, engine);
}

/// Give up the page kept for this version of this file in `folder`.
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

/// Write down that an engine would not draw this version of this document, where a page would
/// have been put.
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

/// Whether an engine has already turned this version of the document down.
///
/// A mark past its age is not an answer any more: what it says is that an engine would not draw
/// the document once, and a document that was locked, or half-copied, or read while a filter
/// was still being installed is one worth asking about again. The mark is dropped here rather
/// than left for a trim to find, because the ask itself is what says it is stale.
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

            // A mark past its age is not an answer any more: what it says is that an engine
            // would not draw the document once, and a document that was locked, or half-copied,
            // or read while a filter was still being installed is one worth asking about again.
            // The mark is dropped here rather than left for a trim to find, because the ask
            // itself is what says it is stale.
            index.entries.remove(&key);
            let _ = std::fs::remove_file(refused_path(&folder, &key));

            false
        }
        _ => false,
    })
    .unwrap_or(false)
}

/// The hover a page was drawn for is over: it is no longer being waited on, so at a budget of
/// nothing it goes now rather than lingering until the next render happens to make room.
///
/// What is released is the page of *this* document, whichever engine drew it, because the side
/// that ends a hover knows the document and not which of the engines was asked for a page.
pub(crate) fn hover_ended(source: &Path) {
    release_held(|_, held| held == source);

    prune();
}

/// Trim the cache to the configured size now, which is what the tray asks for when a smaller
/// size is chosen: what is over the new budget goes at the moment it is set rather than at the
/// next render that happens to pass through here.
pub(crate) fn trim_now() {
    prune();
}

/// The same, for the image folder: what the tray asks for when a smaller `image_disk_cache_mb` is
/// chosen, so what is over the new budget goes when it is set rather than at the next picture
/// that happens to be stored.
pub(crate) fn trim_image_now() {
    prune_folder(&image_folder(), image_limit_bytes(), None);
}

/// The size of the page kept for this document: what a layout places a preview by, and what a
/// wider display compares a slide's export against.
///
/// It is read from the page the first time it is asked for and remembered from then on — the
/// same question is asked more than once per hover, and reading a size out of a PDF is a parse
/// of the document. What is remembered is keyed by the document, its version and its engine
/// rather than by the file the page is kept as: that file's timestamp says when the page was
/// last *used*, which is not a version to read a size against (see `touch`).
pub(crate) fn size(source: &Path, engine: &str) -> Option<(u32, u32)> {
    size_in(&folder()?, source, engine)
}

/// The size of the page kept for this version of this file in `folder`, read the way the size of
/// any page is and remembered the same way.
pub(crate) fn size_image(source: &Path, engine: &str) -> Option<(u32, u32)> {
    size_in(&image_folder(), source, engine)
}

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

/// A page's own size, read from the file it is kept as.
fn read_size(page: &Page) -> Option<(u32, u32)> {
    match page.kind {
        PageKind::Pdf => pdf_preview::page_dimensions(&page.path),
        // A slide's PNG and a workbook's bitmap are both read the way any picture is: the
        // header answers with the size and the decode is not paid for.
        PageKind::Png | PageKind::Bmp => image::ImageReader::open(&page.path)
            .ok()?
            .with_guessed_format()
            .ok()?
            .into_dimensions()
            .ok(),
    }
}

impl FolderIndex {
    /// Drop pages, least recently used first, until the folder fits inside `limit`.
    ///
    /// What a page costs is the size of its file, and a page that cannot be drawn is worth the
    /// same as one that can until it is read: a mark left for a document an engine would not
    /// draw is given up with the rest, since it is the same folder's room either way.
    ///
    /// The page a hover is waiting for is never one of them — it was stored a moment ago and has
    /// not been drawn yet. At a budget of nothing it is the only page left, which is what that
    /// size means: nothing kept *between* hovers rather than no page shown at all.
    ///
    /// Nothing here asks the disk what the folder holds. What is given up is what this table
    /// knows: the folder as it was found, and every page kept since (see `of` and `store`). A
    /// trim that a hover ends runs on the thread that draws the hover, and a walk of the folder
    /// with a timestamp read per file — which is what this was — is a walk of every page of
    /// every document the session has looked at, on that thread, every time a document's hover
    /// ends.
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

            // A page that could not be given up is one this table goes on holding: it is still
            // taking up the folder's room, and the next trim is where it is tried again.
            if std::fs::remove_file(&path).is_ok() {
                total = total.saturating_sub(entry.bytes());
            } else {
                self.entries.insert(key, entry);
            }
        }
    }
}

/// Drop pages, least recently used first, until the folder fits inside the configured budget.
///
/// What a page costs is the size of its file, and a page that cannot be drawn is worth the same
/// as one that can until it is read: a mark left for a document an engine would not draw is
/// counted and given up with the rest, since it is the same folder's room either way.
///
/// The page a hover is waiting for is never one of them — it was stored a moment ago and has
/// not been drawn yet. At a budget of nothing it is the only page left, which is what that size
/// means: nothing kept *between* hovers rather than no page shown at all.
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

/// The same, for a folder the caller names rather than the one pages are kept in — a test's own,
/// since what a trim gives up is given up for good. What such a folder holds is read off the
/// disk the first time it is named, and trimmed from the table after that (see `with_index`).
fn prune_folder(folder: &Path, limit: u64, held: Option<&str>) {
    with_index(folder, |index| index.trim(folder, limit, held));
}

/// Delete whatever a render that was ended mid-flight left behind in the temp folder.
///
/// The pages themselves are not that, and are left where they are — what is cleared there is
/// the files beside the folder they are kept in, since a scratch file a previous run never got
/// to read is not one the next attempt is allowed to find.
///
/// The folders older versions cached in are not this function's business any more: they were
/// written by builds that are gone, and the installer takes them once (see `preinstall-section`
/// in the packaging metadata) rather than every start of the app taking them.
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

    // A conversion's stage folder is a scratch tree under each engine's own workspace, and one
    // left by a run that was ended mid-flight is not a page either. Both sweeps stand down while
    // this run is converting, and this runs on the tray's startup housekeeping.
    crate::engines::libreoffice_render::discard_a_leftover_stage();
    crate::engines::cli_office_render::discard_a_leftover_stage();
}

#[cfg(test)]
mod tests;
