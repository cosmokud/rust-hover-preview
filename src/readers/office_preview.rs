//! Measure and draw the page kept for an Office document; the document's own embedded
//! thumbnail is never read.
//!
//! One source per document, chosen by `src/formats/office_formats.rs::page_engine` (latched
//! `Engine → Office Engine` tray choice + machine availability) and keyed by engine in
//! `document_cache`:
//! `MicrosoftOffice` -> the tier's exported page (`src/engines/office_render.rs`, read by
//! `usable_page`); every other engine (`LibreOffice`, `OnlyOffice`, `WordCraft`, `GridCraft`,
//! `DeckCraft`) -> the page/whole PDF written by the engine beside Office (`engine_page`,
//! `page_for`). `src/formats/libre_formats.rs::engine_page_kind` classifies when an
//! engine-drawn page is shown as `Document`.
//!
//! INVARIANT: a page kept under another engine's key is never read. A miss for the engine in
//! force is a wait for that engine to draw the document, never another engine's page; cache
//! keys carry the engine (`document_cache::key`).
//!
//! WHY no embedded thumbnail: a document's saved thumbnail is small and can be stale (see
//! `ARCHITECTURE.md`); until a page exists the hover shows the `WAITING_BOX` spinner.
//!
//! Nothing is stored here: pages live in the budgeted `document_cache`; page sizes are
//! memoized in its `SIZES` map under the source-version + engine page key
//! (`document_cache::size`). Each call does one size lookup and one raster.

use crate::config::config::{image_decode_limits, read_within_budget, OfficeEngine};
use crate::engines::document_cache::{self, Page, PageKind};
use crate::engines::libreoffice_render;
use crate::engines::office_render;
use crate::formats::office_formats;
use crate::readers::pdf_preview;
use std::io::Cursor;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};

/// Spinner box while a document's page is being rendered: `36` px square, sized to the
/// spinner arc + halo (`src/ui/preview_window/loading_paint.rs::render_loading_frame`).
///
/// CONTRACT: `measure` returns `(WAITING_BOX, WAITING_BOX)` until a page exists. The layout
/// keeps the wait at this fixed corner size (never display-fitted) and moves the window to
/// the page's own size once `measure`/`source_kind` answer with one.
pub(crate) const WAITING_BOX: u32 = 36;

/// What a preview of this document would be drawn from.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum SourceKind {
    /// Page exported by an engine (PDF, or a PowerPoint slide PNG): drawn at any size asked.
    Page,
    /// Workbook used-range picture (PNG, or legacy BMP) where no page could be exported:
    /// only as good as its own pixels.
    Raster,
    /// Nothing to draw yet; a page is on the way (spinner box).
    None,
}

impl SourceKind {
    /// Whether a preview drawn from this source may be enlarged to fill the display.
    /// CONTRACT: `false` only for `Raster` (a bitmap would only stretch; it follows the
    /// configured scale like an image); `Page` and `None` return `true`.
    pub(crate) fn may_be_enlarged(self) -> bool {
        !matches!(self, Self::Raster)
    }
}

/// What a preview of this document would be drawn from; asked by layout before choosing the
/// preview scale (`src/ui/preview_window/preview_scale.rs::scale_of_kind`).
pub(crate) fn source_kind(path: &Path) -> SourceKind {
    if let Some((page, _)) = usable_page(path) {
        // PDF pages and slide PNGs are `Page` (enlargeable); only the workbook used-range
        // picture is `Raster`. A PNG is either a slide export or a workbook picture, so the
        // family is asked the way the render tier does
        // (`src/engines/office_render/worker.rs::page_is_workbook_picture`).
        return match page.kind {
            PageKind::Pdf => SourceKind::Page,
            PageKind::Png if !office_render::page_is_workbook_picture(path, &page) => {
                SourceKind::Page
            }
            PageKind::Png | PageKind::Bmp => SourceKind::Raster,
        };
    }

    // Engine-beside-Office page (PDF from LibreOffice/CLI engines): report `Page` before
    // layout places the hover, or it would be laid out as the waiting box and shown at the
    // spinner's size. `engine_page` is the same engine choice `measure` uses.
    if engine_page(path).is_some() {
        return SourceKind::Page;
    }

    SourceKind::None
}

/// Kept page for `path` under the engine in force (`office_formats::page_engine`), if one is
/// readable; lookup only, starts nothing and waits on nothing.
///
/// CONTRACT: `None` when `page_engine` returns `None` or the engine's key holds no readable
/// page; pages under other engines' keys are never consulted. `MicrosoftOffice` returns
/// `None` here too: its hover page is `usable_page`'s read, its whole artifact is
/// `whole_page_for`.
fn engine_page(path: &Path) -> Option<PathBuf> {
    let engine = office_formats::page_engine(path)?;

    engine_page_for(path, engine)
}

/// Kept hover page for `path` under `engine`, if readable; `None` if missing or unreadable.
///
/// CONTRACT: readable means `pdf_preview::page_dimensions(&page).is_some()`. A page that
/// fails is forgotten under the key it was read from (`document_cache::forget`) so the
/// engine in force draws it again instead of the hover waiting on a corrupt/truncated page
/// that "is already kept" forever (`usable_page` applies the same rule to the tier).
/// GOTCHA: never reads another engine's key; `MicrosoftOffice` returns `None` here (tier
/// page -> `usable_page`, whole artifact -> `whole_page_for`).
pub(crate) fn engine_page_for(path: &Path, engine: OfficeEngine) -> Option<PathBuf> {
    page_for(path, engine, false)
}

/// Kept whole-document artifact for `path` under `engine`, if readable: the PDF a pin's
/// Full Mode viewer opens (`src/engines/pdf_viewer.rs::viewer_pdf_for`).
///
/// Kept apart from the hover's first page where the engine ranges its hover
/// (`document_cache::whole_engine`); non-ranged `OnlyOffice` keeps its one conversion under
/// its own key (`src/engines/cli_office_render.rs::artifact_engine`).
/// Same validation/forget rule as `engine_page_for`, on the artifact read.
pub(crate) fn whole_page_for(path: &Path, engine: OfficeEngine) -> Option<PathBuf> {
    page_for(path, engine, true)
}

fn page_for(path: &Path, engine: OfficeEngine, whole: bool) -> Option<PathBuf> {
    let page = match engine {
        OfficeEngine::LibreOffice => {
            if whole {
                libreoffice_render::whole_rendered_page(path)?
            } else {
                libreoffice_render::rendered_page(path)?
            }
        }
        engine @ (OfficeEngine::OnlyOffice
        | OfficeEngine::WordCraft
        | OfficeEngine::GridCraft
        | OfficeEngine::DeckCraft) => {
            if whole {
                crate::engines::cli_office_render::whole_rendered_page(path, engine)?
            } else {
                crate::engines::cli_office_render::rendered_page(path, engine)?
            }
        }
        // `MicrosoftOffice`: hover page is `usable_page`'s read; only the tier's whole artifact
        // (`office_render::held_whole_page`, `-full` key) is read here.
        OfficeEngine::MicrosoftOffice => {
            if !whole {
                return None;
            }
            office_render::held_whole_page(path)?.path
        }
        // GOTCHA: `ArtCraft` is an aggregate choice expanded to its trio member in
        // `office_formats::OfficeEngine::for_document`; it is never a cache key.
        OfficeEngine::ArtCraft => return None,
    };

    if pdf_preview::page_dimensions(&page).is_none() {
        // Determine which cache key `page` came from so `forget` drops the same one:
        // - `whole`: `-full` key for ranged engines (`ranges_hover`) and `MicrosoftOffice`;
        //   own key for non-ranged `OnlyOffice` (`cli_office_render::artifact_engine`).
        // - hover: a ranged CLI engine or LibreOffice `rendered_page` falls back to the `-full`
        //   artifact when its own key has no usable page; path equality detects that fallback.
        let from_whole_artifact = if whole {
            engine.ranges_hover() || engine == OfficeEngine::MicrosoftOffice
        } else if engine.is_cli() {
            engine.ranges_hover()
                && crate::engines::cli_office_render::whole_rendered_page(path, engine).as_deref()
                    == Some(page.as_path())
        } else {
            engine == OfficeEngine::LibreOffice
                && libreoffice_render::whole_rendered_page(path).as_deref() == Some(page.as_path())
        };
        let name = if from_whole_artifact {
            document_cache::whole_engine(engine.as_str())
        } else {
            engine.as_str().to_owned()
        };
        document_cache::forget(path, &name);
        return None;
    }

    Some(page)
}

/// Kept first page from the Microsoft Office tier (`office_render::held_page`) and its size,
/// if the page is readable and belongs to the engine in force.
///
/// CONTRACT: `None` unless `office_formats::page_engine(path) == Some(MicrosoftOffice)`;
/// a page exported under another engine's choice is left on disk for a later choice, not read.
/// Size lookup is `document_cache::size(path, "microsoft_office")`; if it returns `None`
/// (unreadable PDF/image or invalid size) the page is forgotten via `document_cache::forget`
/// and `None` returned, so the tier re-renders instead of trusting a corrupt page forever.
/// GOTCHA: this runs on MTA threads (`pdf_preview::initialize_apartment`); the Office STA
/// worker's `held_page` lookup deliberately does not parse PDFs (see
/// `src/engines/office_render/worker.rs::held_page`).
fn usable_page(path: &Path) -> Option<(Page, (u32, u32))> {
    if office_formats::page_engine(path) != Some(OfficeEngine::MicrosoftOffice) {
        return None;
    }

    let page = office_render::held_page(path)?;
    if let Some(size) = document_cache::size(path, OfficeEngine::MicrosoftOffice.as_str()) {
        return Some((page, size));
    }

    document_cache::forget(path, OfficeEngine::MicrosoftOffice.as_str());
    None
}

/// Size the layout places a preview of `path` from.
///
/// ORDER: readable tier page (`usable_page`) -> its size; else readable engine page
/// (`engine_page`, already validated, so `page_dimensions` hits its cache) -> its size; else
/// if `office_render::enabled()` (the `Document` gate, `PreviewType::Document.enabled()`)
/// -> `(WAITING_BOX, WAITING_BOX)`; else `None`.
/// CONTRACT: `None` means nothing to show and nothing on the way (e.g. family with no engine,
/// or the Document preview tier is off), so the layout drops the preview instead of spinning.
pub(crate) fn measure(path: &Path) -> Option<(u32, u32)> {
    if let Some((_, size)) = usable_page(path) {
        return Some(size);
    }

    // Engine page already drawn beside Office: measure from it so layout places the hover at
    // the page's own size rather than at the wait box; `page_dimensions` hits the cache that
    // `engine_page`'s validation just filled.
    if let Some(page) = engine_page(path) {
        if let Some(dimensions) = pdf_preview::page_dimensions(&page) {
            return Some(dimensions);
        }
    }

    // No page yet: spinner box while Document previews are enabled (`office_render::enabled`).
    if office_render::enabled() {
        return Some((WAITING_BOX, WAITING_BOX));
    }

    None
}

/// Draw the kept page for `path` into the box the layout planned.
///
/// CONTRACT: `None` when cancelled (`cancel` Acquire), no readable tier page (`usable_page`),
/// or the page fails to decode; engine-drawn pages are loaded by
/// `src/ui/preview_window/load.rs::load_engine_page_for_office`, not here.
/// UNIT: returned frame is opaque BGRA (`pdf_preview::opaque_bgra`), top-down,
/// `width * height * 4` bytes. PDF branch keeps the page's aspect ratio inside the box;
/// PNG/BMP branch resizes to the exact box (layout derives the box from `measure`, same
/// aspect).
pub(crate) fn render(
    path: &Path,
    target_width: u32,
    target_height: u32,
    cancel: Option<&AtomicBool>,
) -> Option<(Vec<u8>, u32, u32)> {
    if cancel
        .map(|cancel| cancel.load(Ordering::Acquire))
        .unwrap_or(false)
    {
        return None;
    }

    let (page, _) = usable_page(path)?;
    render_page(&page, target_width, target_height)
}

/// Draw one kept `Page` into the target box.
/// CONTRACT: `PageKind::Pdf` via `pdf_preview::render_first_page` (renders at the requested
/// size, keeping aspect ratio, so a scaled-up preview stays sharp); `PageKind::Png`/`Bmp`
/// decoded under `read_within_budget` + `image_decode_limits` and resized to exact
/// `target_width` x `target_height`.
fn render_page(page: &Page, target_width: u32, target_height: u32) -> Option<(Vec<u8>, u32, u32)> {
    match page.kind {
        // Render PDF at the requested size instead of enlarging afterward: keeps it sharp.
        PageKind::Pdf => pdf_preview::render_first_page(&page.path, target_width, target_height),
        PageKind::Png | PageKind::Bmp => {
            // Same limits as every other decode: `read_within_budget` then
            // `image_decode_limits` on the `ImageReader`.
            let bytes = read_within_budget(&page.path)?;
            let mut reader = image::ImageReader::new(Cursor::new(&bytes[..]))
                .with_guessed_format()
                .ok()?;
            reader.limits(image_decode_limits());
            let image = reader.decode().ok()?;
            // UNIT: source can far exceed the box (a worksheet corner at screen resolution is
            // millions of pixels). Both axes target <= source -> fast area-average
            // `thumbnail_exact`; otherwise smooth `resize_exact` with `Triangle`. Both resize
            // to the exact target box (no aspect preservation here; `measure` supplies the
            // page's aspect).
            let resized = if target_width <= image.width() && target_height <= image.height() {
                image.thumbnail_exact(target_width, target_height)
            } else {
                image.resize_exact(
                    target_width,
                    target_height,
                    image::imageops::FilterType::Triangle,
                )
            };

            Some((
                pdf_preview::opaque_bgra(resized.to_rgba8().as_raw()),
                target_width,
                target_height,
            ))
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// One-colour 32-bit BMP fixture: 14-byte `BITMAPFILEHEADER` + `BITMAPINFOHEADER` + BGRA
    /// pixels with alpha 0, mirroring the `CF_DIB` wrapper in
    /// `src/engines/office_render/renderers.rs::write_png` (Excel's clipboard DIB has alpha 0).
    fn bmp_bytes(width: u32, height: u32, color: [u8; 4]) -> Vec<u8> {
        let pixel_bytes = width * height * 4;
        let mut dib = Vec::new();
        dib.extend_from_slice(&40u32.to_le_bytes()); // header size
        dib.extend_from_slice(&(width as i32).to_le_bytes());
        dib.extend_from_slice(&(height as i32).to_le_bytes());
        dib.extend_from_slice(&1u16.to_le_bytes()); // planes
        dib.extend_from_slice(&32u16.to_le_bytes()); // bits per pixel
        dib.extend_from_slice(&0u32.to_le_bytes()); // BI_RGB
        dib.extend_from_slice(&pixel_bytes.to_le_bytes());
        for _ in 0..4 {
            dib.extend_from_slice(&0i32.to_le_bytes()); // resolution and colours
        }
        for _ in 0..(width * height) {
            dib.extend_from_slice(&color);
        }

        let mut file = Vec::new();
        file.extend_from_slice(b"BM");
        file.extend_from_slice(&((dib.len() + 14) as u32).to_le_bytes());
        file.extend_from_slice(&0u16.to_le_bytes());
        file.extend_from_slice(&0u16.to_le_bytes());
        file.extend_from_slice(&54u32.to_le_bytes()); // where the pixels start
        file.extend_from_slice(&dib);
        file
    }

    /// Test fixture: writes `bytes` to a temp folder as `page.<kind.extension()>` and returns
    /// the `Page`; only `path` and `kind` are read by `render_page`.
    fn kept_page(kind: PageKind, bytes: &[u8]) -> Page {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-office-tests")
            .join("preview-pages");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let path = folder.join(format!("page.{}", kind.extension()));
        std::fs::write(&path, bytes).expect("a written page");

        Page { path, kind }
    }

    /// CONTRACT: an unreadable page is a miss for the engine that drew it — forgotten so that
    /// engine re-renders; another engine's page for the same document is neither read nor
    /// touched (separate cache keys).
    #[test]
    fn an_unreadable_engine_page_is_given_up_as_a_miss() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-office-tests")
            .join("engine-pages");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let source = folder.join("tagged.docx");
        std::fs::write(&source, b"a document").expect("a written document");

        // `%PDF-` header only, no valid document: `rendered_page` accepts it by header, but
        // `page_dimensions` cannot read a page size -> `engine_page_for` forgets it.
        document_cache::store(
            &source,
            OfficeEngine::LibreOffice.as_str(),
            PageKind::Pdf,
            b"%PDF-1.7 a page",
        )
        .expect("a kept page");
        document_cache::store(
            &source,
            OfficeEngine::OnlyOffice.as_str(),
            PageKind::Pdf,
            b"%PDF-1.7 another page",
        )
        .expect("a kept page");

        assert!(
            libreoffice_render::rendered_page(&source).is_some(),
            "the header alone is what the render engine asked for"
        );
        assert_eq!(
            engine_page_for(&source, OfficeEngine::LibreOffice),
            None,
            "a page nothing can be read out of is no page"
        );
        assert!(
            libreoffice_render::rendered_page(&source).is_none(),
            "and it is given up, so the engine draws the document again"
        );
        assert!(
            crate::engines::cli_office_render::rendered_page(&source, OfficeEngine::OnlyOffice,)
                .is_some(),
            "another engine's page for the same document is untouched"
        );

        document_cache::forget(&source, OfficeEngine::OnlyOffice.as_str());
        let _ = std::fs::remove_file(&source);
    }

    /// CONTRACT: the workbook picture (`PageKind::Bmp` legacy fixture) is drawn to the target
    /// box and `opaque_bgra` forces alpha 255 whatever the source alpha bytes say.
    #[test]
    fn draws_a_workbook_picture_opaquely() {
        let page = kept_page(PageKind::Bmp, &bmp_bytes(2, 2, [40, 90, 200, 0]));
        let (pixels, width, height) = render_page(&page, 4, 4).expect("a drawn picture");

        assert_eq!((width, height), (4, 4));
        assert_eq!(pixels.len(), 4 * 4 * 4);
        assert!(
            pixels
                .as_chunks::<4>()
                .0
                .iter()
                .all(|pixel| pixel[3] == 255),
            "a drawn picture is opaque"
        );
        // UNIT: frame is BGRA; source colour [40, 90, 200] survives as B, G, R.
        assert_eq!(&pixels[..3], &[40, 90, 200]);
    }

    /// CONTRACT: a slide page (`PageKind::Png`) is resized to the exact target box
    /// (8x4 source -> 32x16 target) and its colour survives in BGRA order.
    #[test]
    fn draws_a_slide_at_the_size_it_is_asked_for() {
        let slide = image::RgbaImage::from_pixel(8, 4, image::Rgba([10, 20, 30, 255]));
        let mut written = Cursor::new(Vec::new());
        slide
            .write_to(&mut written, image::ImageFormat::Png)
            .expect("a written slide");

        let page = kept_page(PageKind::Png, &written.into_inner());
        let (pixels, width, height) = render_page(&page, 32, 16).expect("a drawn slide");

        assert_eq!((width, height), (32, 16));
        assert_eq!(pixels.len(), 32 * 16 * 4);
        assert_eq!(&pixels[..3], &[30, 20, 10]);
    }
}
