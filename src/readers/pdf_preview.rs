use crate::config::config::{image_decode_limits, PreviewType};
use crate::shell::cloud_files;
use crate::CONFIG;
use once_cell::sync::Lazy;
use std::fs::File;
use std::io::Read;
use std::os::windows::ffi::OsStrExt;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::SystemTime;
use windows::core::PCWSTR;
use windows::Data::Pdf::{PdfDocument, PdfPage, PdfPageRenderOptions};
use windows::Graphics::Imaging::BitmapEncoder;
use windows::Storage::Streams::{DataReader, IRandomAccessStream, InMemoryRandomAccessStream};
use windows::Win32::System::Com::{
    CoInitializeEx, IStream, COINIT_MULTITHREADED, STGM_READ, STGM_SHARE_DENY_NONE,
};
use windows::Win32::System::WinRT::{CreateRandomAccessStreamOverStream, BSOS_DEFAULT};
use windows::Win32::UI::Shell::SHCreateStreamOnFileEx;
use windows::UI::Color;

/// UNIT: bytes; `%PDF-` may sit behind leading bytes, so `has_pdf_header_in` scans the whole
/// first kilobyte for `PDF_HEADER`, not only offset 0.
const PDF_HEADER_PROBE_BYTES: usize = 1024;
const PDF_HEADER: &[u8] = b"%PDF-";
/// Capacity of both `PAGE_DIMENSIONS` and `BOOK_PAGES` (LRU `BoundedCache`).
const PAGE_DIMENSION_CACHE_MAX_ENTRIES: usize = 512;

/// Fallback page size in DIPs (A4 portrait at 96 DPI) used by
/// `src/ui/preview_window/load.rs::load_pdf_first_page` when `page_dimensions` returns `None`.
/// UNIT: DIPs (96ths of an inch), matching `PdfPage::Size`.
pub const DEFAULT_PAGE_WIDTH: u32 = 794;
pub const DEFAULT_PAGE_HEIGHT: u32 = 1123;

/// Cache identity of a page measurement: file path plus the version it was read from.
/// A rewritten file (different length or mtime) is another key — e.g. re-exported at another
/// page size — so its first page is measured again.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
struct PageDimensionKey {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
}

/// `PageDimensionKey` -> page-1 size in DIPs; `None` caches "could not be read as a PDF" so a
/// broken/non-PDF file is not re-opened on every hover.
type PageDimensionCache = crate::cache::BoundedCache<PageDimensionKey, Option<(u32, u32)>>;

static PAGE_DIMENSIONS: Lazy<Mutex<PageDimensionCache>> = Lazy::new(|| {
    Mutex::new(crate::cache::BoundedCache::new(
        PAGE_DIMENSION_CACHE_MAX_ENTRIES,
    ))
});

/// `PageDimensionKey` -> page chosen by `book_page`; keyed by path+version like a size, so a
/// book converted again is probed again.
///
/// `None` caches "not a readable PDF" so it is not re-parsed on every hover. An all-flat book
/// is still cached as `Some(_)`: `probe_book_page` falls back to page 0 after inspecting
/// `BOOK_PAGES_MAX` pages, and that choice is cached like any other.
type BookPageCache = crate::cache::BoundedCache<PageDimensionKey, Option<BookPage>>;

static BOOK_PAGES: Lazy<Mutex<BookPageCache>> = Lazy::new(|| {
    Mutex::new(crate::cache::BoundedCache::new(
        PAGE_DIMENSION_CACHE_MAX_ENTRIES,
    ))
});

/// Drop both page caches (`PAGE_DIMENSIONS`, `BOOK_PAGES`); called by the away flush
/// (`src/app/away_flush.rs::flush_the_caches`) so the next hover re-reads sizes/book pages.
pub(crate) fn clear_page_caches() {
    if let Ok(mut cache) = PAGE_DIMENSIONS.lock() {
        cache.clear();
    }
    if let Ok(mut cache) = BOOK_PAGES.lock() {
        cache.clear();
    }
}

/// Initialize this thread's COM apartment as MTA (`COINIT_MULTITHREADED`) for the WinRT PDF
/// calls (`PdfDocument::LoadFromStreamAsync` etc.).
/// ORDER: every thread that probes or renders a page must call this once before its first
/// WinRT call; result ignored (a thread already in an STA keeps its apartment).
pub fn initialize_apartment() {
    // SAFETY: `CoInitializeEx` with a null reserved pointer and MTA flag is valid per thread;
    // failure (e.g. `RPC_E_CHANGED_MODE`) is ignored.
    unsafe {
        let _ = CoInitializeEx(None, COINIT_MULTITHREADED);
    }
}

/// Whether `path` has extension `extension`, ASCII case-insensitive.
fn named(path: &Path, extension: &str) -> bool {
    path.extension()
        .and_then(|ext| ext.to_str())
        .map(|ext| ext.eq_ignore_ascii_case(extension))
        .unwrap_or(false)
}

/// Whether `path` is a PDF page this app previews, under the live `CONFIG`: not excluded
/// (`AppConfig::excludes`) and `is_pdf_file_in` with `config.ebook_extensions`.
///
/// CONTRACT: `false` on a poisoned `CONFIG` lock (`unwrap_or(false)`). Callers already holding
/// the config use `is_pdf_file_in`/`is_pdf_file_in_of` instead (no second lock).
/// XREF: the name rule is shared with `src/formats/routing.rs::Page::Pdf`.
pub fn is_pdf_file(path: &Path) -> bool {
    CONFIG
        .lock()
        .map(|config| !config.excludes(path) && is_pdf_file_in(path, &config.ebook_extensions))
        .unwrap_or(false)
}

/// `is_pdf_file` with the caller's already-held `ebook_extensions` list (the form the hook asks
/// in: `src/shell/explorer_hook/probe_trace.rs::is_media_file_with_facts` passes an owned `CONFIG`
/// snapshot to `src/formats/routing.rs::page_of`, which calls `is_pdf_file_in_of` or this).
///
/// GOTCHA: must not re-lock `CONFIG`: callers hold it or derive from a snapshot (`is_pdf_file`
/// above calls this with the guard held), and re-locking a non-reentrant `Mutex` on the same
/// thread deadlocks it — stalling the Explorer watcher and every other thread queued behind it.
/// The cloud check is one `fs::metadata` (`src/shell/cloud_files.rs::needs_download`); callers
/// holding `Facts` call `is_pdf_file_in_of` with `Facts::needs_download` instead.
pub fn is_pdf_file_in(path: &Path, extensions: &[String]) -> bool {
    is_pdf_file_in_of(path, extensions, cloud_files::needs_download(path))
}

/// `is_pdf_file_in` with the cloud-placeholder flag supplied by the caller (already read from
/// the directory entry: `crate::formats::head::Facts::needs_download`).
///
/// CONTRACT: true when `matches_configured_extension(path, extensions)` AND
/// `src/formats/ebook_formats.rs::page_spelling(path)` (the `[ebook]` list's three PDF
/// spellings `pdf`/`pdfa`/`epdf`, so route and loader share one rule), OR `named(path, "ai")`
/// with `!remote` and `has_pdf_header(path)` (a local `.ai` saved with PDF compatibility;
/// `ai` belongs to `[design]`, never to an extension list). A remote `.ai` placeholder is
/// never opened; pdf spellings answer by name without opening either.
pub fn is_pdf_file_in_of(path: &Path, extensions: &[String], remote: bool) -> bool {
    // Name half: caller's list membership AND one of the three PDF spellings
    // (`src/formats/ebook_formats.rs::page_spelling`); one rule for route `Page::Pdf` and
    // this reader.
    if crate::formats::text_formats::matches_configured_extension(path, extensions)
        && crate::formats::ebook_formats::page_spelling(path)
    {
        return true;
    }

    named(path, "ai") && !remote && has_pdf_header(path)
}

/// Whether a PDF preview may be shown for `path`: `is_pdf_file(path)` and the tray's
/// `Preview Types -> Ebook` gate (`PreviewType::Ebook.enabled`, i.e. `ebook_preview_enabled`).
pub fn is_pdf_preview(path: &Path) -> bool {
    is_pdf_file(path) && PreviewType::Ebook.enabled()
}

/// Page 1's size in DIPs, from `PAGE_DIMENSIONS` when this path+version was measured before.
///
/// CONTRACT: `None` means the file could not be read as a PDF; it is cached too (so the file
/// is opened once, not per hover) and callers treat it as "not previewable", never as "use a
/// guessed size".
pub fn page_dimensions(path: &Path) -> Option<(u32, u32)> {
    let key = page_dimension_key(path);
    if let Ok(mut cache) = PAGE_DIMENSIONS.lock() {
        if let Some(cached) = cache.get(&key) {
            return *cached;
        }
    }

    let dimensions = probe_page_dimensions(path);
    remember_page_dimensions(key, dimensions);

    dimensions
}

/// Cache key for `path` at its current version: path + mtime (`Option`) + length (0 when
/// `metadata` fails); a rewritten file gets a new key (see `PageDimensionKey`).
fn page_dimension_key(path: &Path) -> PageDimensionKey {
    let metadata = std::fs::metadata(path).ok();

    PageDimensionKey {
        path: path.to_path_buf(),
        modified: metadata
            .as_ref()
            .and_then(|metadata| metadata.modified().ok()),
        len: metadata.map(|metadata| metadata.len()).unwrap_or(0),
    }
}

/// Record a page size in `PAGE_DIMENSIONS` (after a probe, or after a render's open via
/// `remember_opened_dimensions`) so later `page_dimensions` calls answer from cache without
/// reopening the document.
fn remember_page_dimensions(key: PageDimensionKey, dimensions: Option<(u32, u32)>) {
    if let Ok(mut cache) = PAGE_DIMENSIONS.lock() {
        cache.insert(key, dimensions);
    }
}

/// Record `book_page`'s answer in `BOOK_PAGES` under the same path+version key.
fn remember_book_page(key: PageDimensionKey, page: Option<BookPage>) {
    if let Ok(mut cache) = BOOK_PAGES.lock() {
        cache.insert(key, page);
    }
}

/// Render page 1 into the largest box fitting `max_width` x `max_height` that keeps the page's
/// aspect ratio; return opaque BGRA pixels and the frame's own rendered size.
///
/// CONTRACT: `None` when `has_pdf_header` fails, the document cannot be opened, page 0 cannot
/// be sized/rendered, or the BMP decode fails. Side effect: `remember_opened_dimensions` feeds
/// the opened document's page-1 size to `PAGE_DIMENSIONS` so layout does not reopen it.
/// UNIT: BGRA 4 B/px, top-down, alpha 255 (`opaque_bgra`); output length = width*height*4.
/// WHY no rendered-frame cache: re-rendering one page is cheaper than holding a screenful of
/// pixels; kept page files are the document cache's (`Performance → Disk Cache` in the tray).
pub fn render_first_page(
    path: &Path,
    max_width: u32,
    max_height: u32,
) -> Option<(Vec<u8>, u32, u32)> {
    if !has_pdf_header(path) {
        return None;
    }

    let document = open_document(path)?;
    remember_opened_dimensions(path, &document);
    render_opened_first_page(&document, max_width, max_height)
}

/// Draw page 0 of an opened document into the fitted box (`fit_page`), render, decode.
fn render_opened_first_page(
    document: &PdfDocument,
    max_width: u32,
    max_height: u32,
) -> Option<(Vec<u8>, u32, u32)> {
    let page = document.GetPage(0).ok()?;
    let size = page.Size().ok()?;
    let (render_width, render_height) = fit_page(size.Width, size.Height, max_width, max_height)?;

    let bytes = render_page(&page, render_width, render_height)?;

    decode_rendered_page(&bytes, render_width, render_height)
}

/// UNIT: pages; how many opening pages `probe_book_page` inspects (`0..BOOK_PAGES_MAX`); an
/// all-flat book falls back to page 0 (`first`).
const BOOK_PAGES_MAX: u32 = 8;

/// UNIT: pixels; side of the square each candidate page is rendered at for the one-colour
/// test (`is_flat_page`). Small because only colour uniformity is asked, and the answer is
/// cached in `BOOK_PAGES` so the probe runs once per file version.
const BOOK_PAGE_PROBE: u32 = 48;

/// Page chosen for a converted book's preview: 0-based page index in the PDF, and that page's
/// own size in DIPs (it is what `render_book_page` draws and fits).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct BookPage {
    pub index: u32,
    pub size: (u32, u32),
}

/// First opening page of a converted book (indices `0..BOOK_PAGES_MAX`) that is not a single
/// flat colour, with that page's own size; an all-flat book falls back to page 0 as read.
///
/// WHY: converted books often start with a cover that is one flat colour (a stretched 1-px
/// image) or boilerplate, which says nothing about the book. Only a single-colour page is
/// skipped — any page with content (title page, text, photo, one line) is kept.
/// CONTRACT: `None` when the file is not a PDF, cannot be opened, or page 0 has no valid size;
/// `Some(first)` when every inspected page is flat. A page that cannot be rendered counts as
/// non-flat (`is_flat_page` -> `false`), so it is kept rather than skipped.
/// The answer is cached in `BOOK_PAGES` by path+version; layout
/// (`src/ui/preview_window/dimensions.rs`) and loader
/// (`src/ui/preview_window/load.rs::load_book_page`, `render_book_page`) share that probe.
pub fn book_page(path: &Path) -> Option<BookPage> {
    let key = page_dimension_key(path);
    if let Ok(mut cache) = BOOK_PAGES.lock() {
        if let Some(cached) = cache.get(&key) {
            return *cached;
        }
    }

    let chosen = probe_book_page(path);
    remember_book_page(key, chosen);

    chosen
}

fn probe_book_page(path: &Path) -> Option<BookPage> {
    if !has_pdf_header(path) {
        return None;
    }

    let document = open_document(path)?;

    // This open also reads page 0's size; hand it to `PAGE_DIMENSIONS` so layout's
    // `page_dimensions` does not open the document a second time.
    remember_opened_dimensions(path, &document);

    let mut first: Option<BookPage> = None;

    for index in 0..BOOK_PAGES_MAX {
        let Ok(page) = document.GetPage(index) else {
            break;
        };
        let Some(size) = page
            .Size()
            .ok()
            .and_then(|size| page_size_in_dips(size.Width, size.Height))
        else {
            break;
        };

        let candidate = BookPage { index, size };

        if first.is_none() {
            first = Some(candidate);
        }

        if !is_flat_page(&page) {
            return Some(candidate);
        }
    }

    first
}

/// Whether `page` renders as one colour only (blank/flat page): render at
/// `BOOK_PAGE_PROBE` x `BOOK_PAGE_PROBE`, decode the BMP, test `is_one_colour`.
///
/// WHY draw rather than read content: PDF content is a program; what it draws is the answer.
/// CONTRACT: `false` on render/decode failure or an empty image — an unviewable page is kept,
/// never used to skip a book's page.
fn is_flat_page(page: &PdfPage) -> bool {
    let Some(bytes) = render_page(page, BOOK_PAGE_PROBE, BOOK_PAGE_PROBE) else {
        return false;
    };
    let Ok(image) = image::load_from_memory(&bytes) else {
        return false;
    };

    is_one_colour(&image.to_rgba8())
}

/// Whether every pixel of `image` equals the first; an empty image -> `false` (not flat).
fn is_one_colour(image: &image::RgbaImage) -> bool {
    let mut pixels = image.pixels();
    let Some(first) = pixels.next() else {
        return false;
    };

    pixels.all(|pixel| pixel == first)
}

/// Draw the page `book_page` chose into the box `max_width` x `max_height`, fitted from that
/// page's own size (`fit_page`) and decoded through `decode_rendered_page`.
/// CONTRACT: `None` if `book_page`, open, `GetPage`, render or decode fails; returned frame is
/// opaque BGRA, top-down, `width * height * 4` bytes, fitted to the box (`fit_drawn_page`).
pub fn render_book_page(
    path: &Path,
    max_width: u32,
    max_height: u32,
) -> Option<(Vec<u8>, u32, u32)> {
    let book = book_page(path)?;

    let document = open_document(path)?;
    let page = document.GetPage(book.index).ok()?;

    let (render_width, render_height) = fit_page(
        book.size.0 as f32,
        book.size.1 as f32,
        max_width,
        max_height,
    )?;

    let bytes = render_page(&page, render_width, render_height)?;

    decode_rendered_page(&bytes, render_width, render_height)
}

/// Decode the engine's BMP into the frame this module hands on: opaque BGRA, top-down,
/// `width * height * 4` bytes.
///
/// INVARIANT: decode under `image_decode_limits()` (same alloc budget as every other decode)
/// and fit with `fit_drawn_page` to the requested box before `opaque_bgra`, because the
/// engine's destination is in DIPs and it may return a frame scaled by display DPI.
/// CONTRACT: `None` on decode failure or zero dimensions; `with_guessed_format` detects the
/// BMP encoder output.
fn decode_rendered_page(
    bytes: &[u8],
    render_width: u32,
    render_height: u32,
) -> Option<(Vec<u8>, u32, u32)> {
    let mut reader = image::ImageReader::new(std::io::Cursor::new(bytes))
        .with_guessed_format()
        .ok()?;
    reader.limits(image_decode_limits());

    let image = fit_drawn_page(reader.decode().ok()?, render_width, render_height).to_rgba8();
    let (width, height) = (image.width(), image.height());
    if width == 0 || height == 0 {
        return None;
    }

    Some((opaque_bgra(image.as_raw()), width, height))
}

/// Read page 0's size from an already-open document (`GetPage(0).Size()` ->
/// `page_size_in_dips`) and store it in `PAGE_DIMENSIONS` under `page_dimension_key(path)`.
///
/// WHY: `render_first_page` and `probe_book_page` already opened the document; layout's
/// `page_dimensions` then answers from cache instead of opening it again. `None` (no page 0 or
/// invalid size) is cached too, so a broken file is not reopened every hover.
fn remember_opened_dimensions(path: &Path, document: &PdfDocument) {
    let dimensions = document
        .GetPage(0)
        .ok()
        .and_then(|page| page.Size().ok())
        .and_then(|size| page_size_in_dips(size.Width, size.Height));

    remember_page_dimensions(page_dimension_key(path), dimensions);
}

/// Open the document and read page 0's size in DIPs; `None` if the header check, open, page
/// lookup or size validation fails.
fn probe_page_dimensions(path: &Path) -> Option<(u32, u32)> {
    if !has_pdf_header(path) {
        return None;
    }

    let document = open_document(path)?;
    let size = document.GetPage(0).ok()?.Size().ok()?;
    page_size_in_dips(size.Width, size.Height)
}

/// Validate and round a `PdfPage::Size` (`width`/`height` in DIPs): rejects non-finite or
/// non-positive values, rounds to nearest and clamps each axis to >= 1.
/// UNIT: output is DIPs (96/inch), same unit as `PdfPage::Size` and `DEFAULT_PAGE_*`.
fn page_size_in_dips(width: f32, height: f32) -> Option<(u32, u32)> {
    if !width.is_finite() || !height.is_finite() || width <= 0.0 || height <= 0.0 {
        return None;
    }

    Some((
        (width.round() as u32).max(1),
        (height.round() as u32).max(1),
    ))
}

/// Fit a page of `width` x `height` DIPs inside `max_width` x `max_height` preserving aspect
/// ratio (letterboxed, not stretched): scale = min of the two axis ratios, each target axis
/// rounded and clamped to `1..=box` on that axis. `None` on invalid page size or zero box.
fn fit_page(width: f32, height: f32, max_width: u32, max_height: u32) -> Option<(u32, u32)> {
    let (page_width, page_height) = page_size_in_dips(width, height)?;
    if max_width == 0 || max_height == 0 {
        return None;
    }

    let scale = (max_width as f32 / page_width as f32).min(max_height as f32 / page_height as f32);
    let target_width = (page_width as f32 * scale)
        .round()
        .clamp(1.0, max_width as f32) as u32;
    let target_height = (page_height as f32 * scale)
        .round()
        .clamp(1.0, max_height as f32) as u32;

    Some((target_width, target_height))
}

/// Fit a frame the PDF engine drew back into the requested box (`max_width` x `max_height`).
///
/// GOTCHA: `PdfPageRenderOptions::SetDestinationWidth`/`SetDestinationHeight` are in DIPs and
/// the engine converts them with the display's DPI scale: on a display that is the one the
/// system is scaled by (150%/200%) the returned frame is 1.5x/2x the requested pixels.
/// `src/ui/preview_window/paint.rs::render_layered_preview_at` sizes the window to the frame
/// returned, so an overscaled frame would draw past the display edge layout fitted into.
///
/// CONTRACT: no-op when the frame already fits both axes (`<=`), returned untouched with no
/// resample; otherwise `image::DynamicImage::thumbnail` preserves aspect ratio and fits inside
/// the box. Inputs are clamped to >= 1.
fn fit_drawn_page(
    image: image::DynamicImage,
    max_width: u32,
    max_height: u32,
) -> image::DynamicImage {
    let (max_width, max_height) = (max_width.max(1), max_height.max(1));

    if image.width() <= max_width && image.height() <= max_height {
        return image;
    }

    image.thumbnail(max_width, max_height)
}

/// Open `path` as a `PdfDocument` over a COM `IStream` on the file itself (no app-side `Vec`
/// read of the whole file).
///
/// GOTCHA: WinRT's `StorageFile.GetFileFromPathAsync` refuses verbatim `\\?\` paths, which
/// the rest of the app produces; `SHCreateStreamOnFileEx` takes the path directly
/// (`STGM_READ | STGM_SHARE_DENY_NONE`) and `CreateRandomAccessStreamOverStream` wraps it as
/// the WinRT stream `LoadFromStreamAsync` consumes.
/// ORDER: caller's thread must be MTA (`initialize_apartment`); `LoadFromStreamAsync(..).get()`
/// blocks until loaded and returns `None` on failure.
fn open_document(path: &Path) -> Option<PdfDocument> {
    let mut wide: Vec<u16> = path.as_os_str().encode_wide().collect();
    wide.push(0);

    // SAFETY: `wide` is NUL-terminated and lives through the call; `SHCreateStreamOnFileEx`
    // returns an `IStream` borrowed by `CreateRandomAccessStreamOverStream` (ref-counted).
    let stream: IRandomAccessStream = unsafe {
        let file = SHCreateStreamOnFileEx(
            PCWSTR(wide.as_ptr()),
            STGM_READ.0 | STGM_SHARE_DENY_NONE.0,
            0,
            false,
            None::<&IStream>,
        )
        .ok()?;

        CreateRandomAccessStreamOverStream(&file, BSOS_DEFAULT).ok()?
    };

    PdfDocument::LoadFromStreamAsync(&stream).ok()?.get().ok()
}

/// Render `page` to BMP bytes at `width` x `height`.
/// GOTCHA: destination is in DIPs, so the engine applies the display's DPI scale
/// (`decode_rendered_page` -> `fit_drawn_page` fits it back into the requested box).
fn render_page(page: &PdfPage, width: u32, height: u32) -> Option<Vec<u8>> {
    let options = PdfPageRenderOptions::new().ok()?;
    options.SetDestinationWidth(width).ok()?;
    options.SetDestinationHeight(height).ok()?;
    // A PDF page has no background; the preview composites the frame over the configured
    // background, so paint white here before `opaque_bgra` forces alpha 255.
    options
        .SetBackgroundColor(Color {
            A: 255,
            R: 255,
            G: 255,
            B: 255,
        })
        .ok()?;
    // Uncompressed BMP: encoder is cheap and the decode on this side is a header parse
    // instead of a PNG inflate.
    options
        .SetBitmapEncoderId(BitmapEncoder::BmpEncoderId().ok()?)
        .ok()?;

    let stream = InMemoryRandomAccessStream::new().ok()?;
    page.RenderWithOptionsToStreamAsync(&stream, &options)
        .ok()?
        .get()
        .ok()?;

    read_stream_bytes(&stream)
}

/// Read the whole `InMemoryRandomAccessStream` into a `Vec<u8>`; `None` when the size is 0
/// or any WinRT step (`GetInputStreamAt`, `CreateDataReader`, `LoadAsync`, `ReadBytes`) fails.
fn read_stream_bytes(stream: &InMemoryRandomAccessStream) -> Option<Vec<u8>> {
    let length = stream.Size().ok()? as usize;
    if length == 0 {
        return None;
    }

    let input = stream.GetInputStreamAt(0).ok()?;
    let reader = DataReader::CreateDataReader(&input).ok()?;
    reader.LoadAsync(length as u32).ok()?.get().ok()?;

    let mut bytes = vec![0u8; length];
    reader.ReadBytes(&mut bytes).ok()?;
    Some(bytes)
}

/// Convert straight-alpha RGBA bytes to BGRA with alpha forced to 255 (opaque), the frame
/// form the preview/GDI path expects. PDF pages are painted on white in `render_page`; Office
/// workbook pictures can carry alpha 0 (Excel's DIB), so forcing the fourth byte keeps either
/// source opaque and visible.
/// CONTRACT: output length is `4 * (rgba.len() / 4)`; a trailing partial chunk is dropped.
/// UNIT: BGRA byte order (B at 0, G at 1, R at 2, A at 3). Shared with
/// `src/readers/office_preview.rs::render_page`.
pub(crate) fn opaque_bgra(rgba: &[u8]) -> Vec<u8> {
    let mut bgra = Vec::with_capacity(rgba.len());
    for chunk in rgba.chunks(4) {
        if chunk.len() == 4 {
            bgra.push(chunk[2]); // B
            bgra.push(chunk[1]); // G
            bgra.push(chunk[0]); // R
            bgra.push(255); // A
        }
    }
    bgra
}

/// Whether `path` opens with `%PDF-` within the first `PDF_HEADER_PROBE_BYTES` bytes, checked
/// before the file reaches the OS PDF parser (a mislabeled file never does).
/// CONTRACT: `false` when opening or reading fails; reads at most 1024 bytes.
fn has_pdf_header(path: &Path) -> bool {
    let Ok(mut file) = File::open(path) else {
        return false;
    };

    let mut probe = [0u8; PDF_HEADER_PROBE_BYTES];
    let read = match file.read(&mut probe) {
        Ok(read) => read,
        Err(_) => return false,
    };

    has_pdf_header_in(&probe[..read])
}

/// Same check on in-memory bytes, clamped to `PDF_HEADER_PROBE_BYTES`.
fn has_pdf_header_in(bytes: &[u8]) -> bool {
    let probe = &bytes[..bytes.len().min(PDF_HEADER_PROBE_BYTES)];

    probe
        .windows(PDF_HEADER.len())
        .any(|window| window == PDF_HEADER)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// CONTRACT: `is_pdf_file_in` accepts the three `[ebook]` PDF spellings only while the
    /// caller's list claims them (`DEFAULT_EBOOK_EXTENSIONS`); a name removed from the list
    /// (e.g. `pdf` absent from `cbc,cbr,cbz`) is not a page.
    #[test]
    fn reads_a_page_name_out_of_the_list_it_is_given() {
        let list = crate::formats::text_formats::sanitize_extension_list(
            crate::formats::lists::DEFAULT_EBOOK_EXTENSIONS,
        );

        for name in ["report.pdf", "archived.pdfa", "encapsulated.epdf"] {
            assert!(
                is_pdf_file_in(Path::new(name), &list),
                "`{name}` is a page the engine opens"
            );
        }

        assert!(
            !is_pdf_file_in(Path::new("notes.txt"), &list),
            "a name the list does not hold is not a page"
        );

        let without_the_page_names =
            crate::formats::text_formats::sanitize_extension_list("cbc,cbr,cbz");
        assert!(
            !is_pdf_file_in(Path::new("report.pdf"), &without_the_page_names),
            "and a name taken out of the list is answered by what it is rather than by a list"
        );
    }

    /// CONTRACT: `.ai` is a PDF page only when the file bytes carry `%PDF-` (saved with PDF
    /// compatibility); a PostScript `.ai` is not a page. `.ai` is not in the `[ebook]` list.
    #[test]
    fn reads_an_illustrator_document_by_its_own_header() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-pdf-tests")
            .join("illustrator");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let list = crate::formats::text_formats::sanitize_extension_list(
            crate::formats::lists::DEFAULT_EBOOK_EXTENSIONS,
        );

        let compatible = folder.join("artwork.ai");
        std::fs::write(&compatible, b"%PDF-1.7\none page").expect("a written file");
        assert!(
            is_pdf_file_in(&compatible, &list),
            "a document saved with PDF compatibility is page one of a PDF"
        );

        let postscript = folder.join("drawn.ai");
        std::fs::write(&postscript, b"%!PS-Adobe-3.0\n").expect("a written file");
        assert!(
            !is_pdf_file_in(&postscript, &list),
            "and one saved without it is PostScript, which is not a page any engine here draws"
        );

        let _ = std::fs::remove_file(&compatible);
        let _ = std::fs::remove_file(&postscript);
    }

    /// `PageDimensionKey` changes when the file is rewritten (length/mtime), so a re-saved
    /// file is measured again instead of keeping the old page shape.
    #[test]
    fn measures_a_page_again_when_the_file_is_saved_again() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-pdf-tests")
            .join("dimensions");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let path = folder.join("measured.pdf");
        std::fs::write(&path, b"one page").expect("a written file");

        let first = page_dimension_key(&path);
        assert_eq!(first, page_dimension_key(&path));

        std::fs::write(&path, b"another page, and a longer one").expect("a rewritten file");
        assert_ne!(
            first,
            page_dimension_key(&path),
            "a rewritten file is measured again"
        );

        let _ = std::fs::remove_file(&path);
    }

    /// CONTRACT: `fit_drawn_page` fits a frame the engine overscaled by display DPI (150% or
    /// 200%; destination was in DIPs) back within the requested box, taking that box's size
    /// (within 1 px rounding).
    #[test]
    fn draws_a_page_the_engine_overscaled_into_the_box_it_was_given() {
        // UNIT: 1000x1400 box; engine returned 1500x2100 (150%) and 2000x2800 (200%).
        for (drawn_at, given) in [((1500, 2100), (1000, 1400)), ((2000, 2800), (1000, 1400))] {
            let page = image::DynamicImage::ImageRgba8(image::RgbaImage::from_pixel(
                drawn_at.0,
                drawn_at.1,
                image::Rgba([10, 20, 30, 255]),
            ));

            let drawn = fit_drawn_page(page, given.0, given.1);
            let (width, height) = (drawn.width(), drawn.height());

            assert!(
                width <= given.0 && height <= given.1,
                "a page drawn at {drawn_at:?} is drawn inside the box it was given, not {width} by {height}"
            );
            assert!(
                width.abs_diff(given.0) <= 1 && height.abs_diff(given.1) <= 1,
                "and it takes the size of that box rather than less of it: {width} by {height} for {given:?}"
            );
        }
    }

    /// CONTRACT: `fit_drawn_page` preserves aspect ratio: 2000x500 into 1000x1000 ->
    /// 1000x250 (drawn down by the limiting axis, not stretched).
    #[test]
    fn keeps_the_pages_own_shape_when_fitting_it_into_the_box() {
        let page = image::DynamicImage::ImageRgba8(image::RgbaImage::from_pixel(
            2000,
            500,
            image::Rgba([10, 20, 30, 255]),
        ));

        let drawn = fit_drawn_page(page, 1000, 1000);

        assert_eq!((drawn.width(), drawn.height()), (1000, 250));
    }

    /// CONTRACT: a frame already `<=` the box is returned untouched (no resample);
    /// 4x3 into 800x600 keeps the exact pixels.
    #[test]
    fn hands_a_page_that_is_already_inside_the_box_on_untouched() {
        let page = image::RgbaImage::from_fn(4, 3, |x, y| image::Rgba([x as u8, y as u8, 0, 255]));

        let drawn = fit_drawn_page(image::DynamicImage::ImageRgba8(page.clone()), 800, 600);

        assert_eq!((drawn.width(), drawn.height()), (4, 3));
        assert_eq!(
            drawn.to_rgba8().as_raw(),
            page.as_raw(),
            "the pixels the engine drew are the pixels that are shown"
        );
    }

    /// CONTRACT: `is_one_colour` is true for a flat colour (cover swatch / blank page) and
    /// false for any differing pixel or gradient; a 0x0 image returns `false` (not flat, so a
    /// converted book keeps it).
    #[test]
    fn reads_a_page_of_one_colour_as_a_page_with_nothing_on_it() {
        let flat = image::RgbaImage::from_pixel(64, 64, image::Rgba([130, 41, 45, 255]));
        assert!(
            is_one_colour(&flat),
            "the cover the quick start guide ships is one pixel of one colour, stretched over a page"
        );

        let blank = image::RgbaImage::from_pixel(64, 64, image::Rgba([255, 255, 255, 255]));
        assert!(is_one_colour(&blank), "and a blank page is one colour too");

        let mut lined = flat.clone();
        lined.put_pixel(32, 32, image::Rgba([129, 41, 45, 255]));
        assert!(
            !is_one_colour(&lined),
            "a page with one pixel of another shade is a page with something on it"
        );

        assert!(
            !is_one_colour(&image::RgbaImage::from_fn(64, 64, |x, _| image::Rgba([
                x as u8, 0, 0, 255
            ]))),
            "and so is a page drawn in a gradient"
        );

        assert!(
            !is_one_colour(&image::RgbaImage::new(0, 0)),
            "a page with no pixels at all is not a page to judge"
        );
    }

    /// Ignored probe over PDF paths in `RHP_PDF_PROBE` (`;` separated): prints `page_dimensions`,
    /// `book_page`, and the sizes of `render_first_page`/`render_book_page` inside a 1000x1400
    /// box through the real engine; asserts frame byte length and fit within box.
    ///
    /// Ignored because it needs real files and the engine's returned size depends on display
    /// DPI (see `fit_drawn_page`). Usage:
    /// `$env:RHP_PDF_PROBE = "<project-root>\docs\report.pdf"`
    /// `cargo test -- --ignored --nocapture pdf_engine_probe`
    #[test]
    #[ignore = "reads the files named in RHP_PDF_PROBE"]
    fn pdf_engine_probe() {
        let Ok(list) = std::env::var("RHP_PDF_PROBE") else {
            println!("set RHP_PDF_PROBE to one or more paths, separated by ';'");
            return;
        };

        initialize_apartment();

        let (max_width, max_height) = (1000, 1400);
        for path in list
            .split(';')
            .map(str::trim)
            .filter(|path| !path.is_empty())
            .map(PathBuf::from)
        {
            println!(
                "\n--- {} ---\npage: {:?} dips\ndrawn into: {max_width} by {max_height}\nbook page: {:?}",
                path.display(),
                page_dimensions(&path),
                book_page(&path)
            );

            let drawn = render_first_page(&path, max_width, max_height);
            let Some((pixels, width, height)) = drawn else {
                println!("nothing was drawn");
                continue;
            };

            println!("drawn: {width} by {height}");
            assert_eq!(
                pixels.len(),
                width as usize * height as usize * 4,
                "the pixels are the size the page reports"
            );
            assert!(
                width <= max_width && height <= max_height,
                "the page is drawn inside the box it was given, not {width} by {height}"
            );

            let Some((pixels, width, height)) = render_book_page(&path, max_width, max_height)
            else {
                println!("no page of the book was drawn");
                continue;
            };

            println!("book drawn: {width} by {height}");
            assert_eq!(
                pixels.len(),
                width as usize * height as usize * 4,
                "the pixels of the book's page are the size it reports"
            );
        }
    }
}

#[cfg(test)]
mod clear_tests {
    use super::*;

    #[test]
    fn clearing_the_page_caches_gives_the_sizes_and_book_pages_back() {
        let key = page_dimension_key(Path::new("cleared.pdf"));
        PAGE_DIMENSIONS
            .lock()
            .expect("page dimensions")
            .insert(key.clone(), Some((600, 800)));
        BOOK_PAGES
            .lock()
            .expect("book pages")
            .insert(key.clone(), None);

        clear_page_caches();

        assert!(
            PAGE_DIMENSIONS
                .lock()
                .expect("page dimensions")
                .get(&key)
                .is_none(),
            "the measured page size is given back"
        );
        assert!(
            BOOK_PAGES.lock().expect("book pages").get(&key).is_none(),
            "and the picked book page goes with it"
        );
    }
}
