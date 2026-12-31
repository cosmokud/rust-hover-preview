use crate::config::config::{image_decode_limits, read_within_budget};
use crate::engines::document_cache::{self, PageKind};
use crate::formats::office_formats::OfficeApp;
use crate::paths::plain_path;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU32, Ordering};
use std::time::Duration;

use windows::core::VARIANT;
use windows::Win32::Foundation::HGLOBAL;
use windows::Win32::System::DataExchange::{
    CloseClipboard, EmptyClipboard, GetClipboardData, OpenClipboard,
};
use windows::Win32::System::Memory::{GlobalLock, GlobalSize, GlobalUnlock};
use windows::Win32::System::Ole::CF_DIB;

use super::com::{path_variant, Object};

/// Minimum slide export width.
/// UNIT: pixels (640); floor of `slide_export_width`'s clamp
/// `MIN_SLIDE_EXPORT_WIDTH..=MAX_SLIDE_EXPORT_WIDTH`.
const MIN_SLIDE_EXPORT_WIDTH: u32 = 640;
/// Maximum slide export width.
/// UNIT: pixels (1920); ceiling of `slide_export_width`'s clamp, bounding PNG size on huge
/// displays. XREF: `slide_export_width`, `src/engines/office_render/tests.rs`.
pub(super) const MAX_SLIDE_EXPORT_WIDTH: u32 = 1920;
/// Threshold at which `PreparedSource::new` copies a document into the temp folder.
/// UNIT: Unicode scalar count (`plain.chars().count()`) of the `plain_path` form, not bytes.
/// WHY: Office does not accept verbatim `\\?\` / `\\?\UNC\` paths and cannot open plain paths
/// this long; a copy in the short temp folder gives COM `Open` an openable name.
const MAX_OFFICE_PATH: usize = 240;
/// Maximum rows of a worksheet's used range copied as a picture by `copy_used_range_picture`.
/// UNIT: cells (40); initial clamp in `picture_range` before pixel-budget fitting.
const PICTURE_MAX_ROWS: i32 = 40;
/// Maximum columns of a worksheet's used range copied as a picture by `copy_used_range_picture`.
/// UNIT: cells (14); initial clamp in `picture_range` before pixel-budget fitting.
const PICTURE_MAX_COLUMNS: i32 = 14;
/// Maximum picture width.
/// UNIT: pixels (900.0); `picture_range` cuts the copied window until its size at
/// `PICTURE_PIXELS_PER_POINT` fits. Deliberately below display width: the picture is a raster
/// shown at the configured document scale, never enlarged to fill the screen
/// (`src/readers/office_preview.rs::SourceKind::Raster`), and millions of pixels are slow to
/// copy/write/draw.
const PICTURE_MAX_PIXELS_WIDTH: f64 = 900.0;
/// Maximum picture height.
/// UNIT: pixels (700.0); paired with `PICTURE_MAX_PIXELS_WIDTH` in `picture_range`.
const PICTURE_MAX_PIXELS_HEIGHT: f64 = 700.0;
/// Minimum rows a picture window may be cut down to in `picture_range`.
/// UNIT: cells (4).
/// CONTRACT: `picture_range` clamps a fitted size to `PICTURE_MIN_ROWS.min(rows)..=rows` (see
/// `fitted_cells`), so a used range with fewer than 4 rows (or 3 columns) that exceeds the pixel
/// budget stays at its own size instead of panicking in `i32::clamp(min > max)`.
const PICTURE_MIN_ROWS: i32 = 4;
/// Minimum columns a picture window may be cut down to in `picture_range`; see `PICTURE_MIN_ROWS`.
/// UNIT: cells (3).
const PICTURE_MIN_COLUMNS: i32 = 3;
/// Maximum fitting iterations of `picture_range` before copying the current window as it stands.
const PICTURE_FIT_ATTEMPTS: usize = 6;
/// Points-to-pixels factor for Excel's 96 DPI layout (`96/72`; 1 pt = 1/72 in).
/// UNIT: pixels per point, applied to `Range.Width`/`Range.Height` in `picture_range`.
const PICTURE_PIXELS_PER_POINT: f64 = 96.0 / 72.0;
/// Attempts to open the clipboard and read a `CF_DIB` before giving up.
/// UNIT: tries (5); 30 ms sleep between attempts in `clipboard_dib_inner`.
/// WHY: the clipboard is shared with every other process and `OpenClipboard` can fail transiently.
const CLIPBOARD_ATTEMPTS: usize = 5;
/// Attempts and inter-attempt delay for `Range.CopyPicture`.
/// UNIT: tries (3), milliseconds (120); `copy_used_range_picture` loops over both.
/// WHY: the first `CopyPicture` on a freshly opened workbook is regularly refused (`CopyPicture`
/// property exception) while Excel finishes laying the sheet out; one attempt left whole workbooks
/// with no preview.
const PICTURE_COPY_ATTEMPTS: usize = 3;
const PICTURE_COPY_RETRY_MS: u64 = 120;
/// `XlPictureAppearance::xlScreen` (1) and `XlCopyPictureFormat::xlBitmap` (2), passed positionally
/// to `Range.CopyPicture` in `copy_used_range_picture`.
const XL_SCREEN: i32 = 1;
const XL_BITMAP: i32 = 2;
/// Maximum rows of the used-range window `export_first_page` exports for page 1.
/// UNIT: cells (128); `used_window` returns `None` when the used range fits within
/// `PAGE_MAX_ROWS` x `PAGE_MAX_COLUMNS`, else resizes the range to this window.
/// WHY: `ExportAsFixedFormat` paginates the whole used range (stray formatting can make it
/// hundreds of thousands of empty cells); a printed page fits well inside this window and
/// pagination runs top-left, so page 1 of the window is page 1 of the sheet.
const PAGE_MAX_ROWS: i32 = 128;
/// Maximum columns of the used-range window `export_first_page` exports for page 1; see
/// `PAGE_MAX_ROWS`. UNIT: cells (64).
const PAGE_MAX_COLUMNS: i32 = 64;

/// `Application.DisplayAlerts` value that suppresses dialogs in `app_kind`.
/// CONTRACT: Word `0` (`wdAlertsNone`), PowerPoint `1` (`ppAlertsNone`), Excel `false`.
/// XREF: saved/restored around each render by
/// `src/engines/office_render/engines.rs::Engine::{take_settings, restore_settings}`.
pub(super) fn alerts_off(app_kind: OfficeApp) -> VARIANT {
    match app_kind {
        OfficeApp::Word => VARIANT::from(0i32),       // wdAlertsNone
        OfficeApp::Excel => VARIANT::from(false),     // DisplayAlerts is a boolean
        OfficeApp::PowerPoint => VARIANT::from(1i32), // ppAlertsNone
    }
}

// --------------------------------------------------------------- the render

/// Export page 1 of a Word document as `target.file("pdf")` (`wdExportFromTo`, range 1..1), hidden
/// and read-only.
/// CONTRACT: `true` only when the COM export call returned a value; the file itself is validated
/// and read by `take_render`.
pub(super) fn render_word(app: &Object, source: &Path, target: &RenderTarget) -> bool {
    let Some(documents) = app.member("Documents") else {
        return false;
    };
    let opened = documents.call(
        "Open",
        &[
            ("FileName", path_variant(source)),
            ("ReadOnly", VARIANT::from(true)),
            ("AddToRecentFiles", VARIANT::from(false)),
            ("ConfirmConversions", VARIANT::from(false)),
            // GOTCHA: hidden document window even when the app instance is the user's visible one.
            ("Visible", VARIANT::from(false)),
        ],
    );
    let Some(document) = opened.and_then(Object::from_variant) else {
        return false;
    };

    let rendered = document
        .call(
            "ExportAsFixedFormat",
            &[
                ("OutputFileName", path_variant(&target.file("pdf"))),
                ("ExportFormat", VARIANT::from(17i32)), // wdExportFormatPDF
                ("OpenAfterExport", VARIANT::from(false)),
                ("Range", VARIANT::from(3i32)), // wdExportFromTo
                ("From", VARIANT::from(1i32)),
                ("To", VARIANT::from(1i32)),
            ],
        )
        .is_some();

    let _ = document.call("Close", &[("SaveChanges", VARIANT::from(false))]);
    rendered
}

/// Export the whole Word document as one PDF for a pin's Full Mode viewer.
/// CONTRACT: same hidden read-only open/close as `render_word`, but `Range = 0`
/// (`wdExportAllDocument`) instead of 1..1. XREF:
/// `src/engines/office_render/worker.rs::render_whole_request` stores the bytes only when they
/// start with `%PDF-`, under `document_cache::whole_engine(...)` (`<engine>-full`), so the hover
/// page and whole document have separate cache keys.
pub(super) fn render_word_whole(app: &Object, source: &Path, target: &RenderTarget) -> bool {
    let Some(documents) = app.member("Documents") else {
        return false;
    };
    let opened = documents.call(
        "Open",
        &[
            ("FileName", path_variant(source)),
            ("ReadOnly", VARIANT::from(true)),
            ("AddToRecentFiles", VARIANT::from(false)),
            ("ConfirmConversions", VARIANT::from(false)),
            // GOTCHA: hidden document window even when the app instance is the user's visible one.
            ("Visible", VARIANT::from(false)),
        ],
    );
    let Some(document) = opened.and_then(Object::from_variant) else {
        return false;
    };

    let rendered = document
        .call(
            "ExportAsFixedFormat",
            &[
                ("OutputFileName", path_variant(&target.file("pdf"))),
                ("ExportFormat", VARIANT::from(17i32)), // wdExportFormatPDF
                ("OpenAfterExport", VARIANT::from(false)),
                ("Range", VARIANT::from(0i32)), // wdExportAllDocument
            ],
        )
        .is_some();

    let _ = document.call("Close", &[("SaveChanges", VARIANT::from(false))]);
    rendered
}

/// Export page 1 of an Excel workbook to `target.file("pdf")`, or a used-range picture PNG when
/// no page can be exported.
/// CONTRACT: prints page 1 when `printer_installed(app)`; on a printer-less machine, or on the
/// retry after a failed export (`retrying`), falls back to `copy_used_range_picture` (PNG). `false`
/// if workbook open fails or neither path produces output.
pub(super) fn render_excel(
    app: &Object,
    source: &Path,
    target: &RenderTarget,
    retrying: bool,
) -> bool {
    let Some(workbooks) = app.member("Workbooks") else {
        return false;
    };
    let opened = workbooks.call(
        "Open",
        &[
            ("FileName", path_variant(source)),
            ("UpdateLinks", VARIANT::from(0i32)),
            ("ReadOnly", VARIANT::from(true)),
            ("AddToMru", VARIANT::from(false)),
            ("IgnoreReadOnlyRecommended", VARIANT::from(true)),
        ],
    );
    let Some(workbook) = opened.and_then(Object::from_variant) else {
        return false;
    };

    // CONTRACT: Excel's page export goes through the print pipeline and needs a printer; a machine
    // with none (distinct from a sheet without a print area) cannot export a page.
    // WHY: with a printer, a failed export is the instance declining rather than the document
    // failing, so the picture fallback is tried only on an attempt that is already a retry
    // (`retrying == true`); copying from an instance that just refused to export would be refused
    // again after the clipboard retries. Without a printer the picture is the primary answer.
    let has_printer = printer_installed(app);
    let printed = has_printer && export_first_page(&workbook, target);
    let rendered =
        printed || ((!has_printer || retrying) && copy_used_range_picture(&workbook, target));

    let _ = workbook.call("Close", &[("SaveChanges", VARIANT::from(false))]);
    rendered
}

/// Export the whole workbook as one PDF for a pin's Full Mode viewer.
/// CONTRACT: hidden read-only open; `Workbook.ExportAsFixedFormat` with `Type = 0` (`xlTypePDF`)
/// and no page range, so every printable sheet lands in `target.file("pdf")` and is stored by
/// `src/engines/office_render/worker.rs::render_whole_request` under the `-full` key.
/// GOTCHA: same print pipeline as a page export, so with no printer this returns `false` without
/// asking; the pin keeps the hover's first page (a workbook picture when no printer).
pub(super) fn render_excel_whole(app: &Object, source: &Path, target: &RenderTarget) -> bool {
    let Some(workbooks) = app.member("Workbooks") else {
        return false;
    };
    let opened = workbooks.call(
        "Open",
        &[
            ("FileName", path_variant(source)),
            ("UpdateLinks", VARIANT::from(0i32)),
            ("ReadOnly", VARIANT::from(true)),
            ("AddToMru", VARIANT::from(false)),
            ("IgnoreReadOnlyRecommended", VARIANT::from(true)),
        ],
    );
    let Some(workbook) = opened.and_then(Object::from_variant) else {
        return false;
    };

    // GOTCHA: same print pipeline as a page export; no printer means no layout, so return false
    // without asking and let the pin keep the hover's first page (the workbook picture).
    let has_printer = printer_installed(app);
    let rendered = has_printer
        && workbook
            .call(
                "ExportAsFixedFormat",
                &[
                    ("Type", VARIANT::from(0i32)), // xlTypePDF
                    ("Filename", path_variant(&target.file("pdf"))),
                    ("OpenAfterPublish", VARIANT::from(false)),
                ],
            )
            .is_some();

    let _ = workbook.call("Close", &[("SaveChanges", VARIANT::from(false))]);
    rendered
}

/// Export the first worksheet's first printed page to `target.file("pdf")`.
/// CONTRACT: tries `used_window` (top-left `PAGE_MAX_ROWS` x `PAGE_MAX_COLUMNS` window) first
/// when the used range exceeds it; removes any leftover output on failure and retries the whole
/// sheet. `true` when an export succeeded and the file exists.
/// WHY: `ExportAsFixedFormat` paginates the entire used range (including empty styled cells);
/// pagination starts top-left, so page 1 of the window is page 1 of the sheet, and a sheet that
/// already fits the window is exported unchanged.
fn export_first_page(workbook: &Object, target: &RenderTarget) -> bool {
    let Some(sheet) = workbook
        .member("Worksheets")
        .and_then(|sheets| sheets.item(1))
    else {
        return false;
    };
    let output = target.file("pdf");

    if let Some(window) = used_window(&sheet) {
        if export_page(&window, &output) {
            return true;
        }
        // INVARIANT: remove any partial output before trying the whole sheet; `export_page`
        // answers true only if its own output exists, and a stale file would mislead the caller.
        let _ = std::fs::remove_file(&output);
    }

    export_page(&sheet, &output)
}

/// Export page 1 of `source` (a worksheet or a window range) to `output`.
/// CONTRACT: asks `ExportAsFixedFormat` with `Type = 0` (`xlTypePDF`), `From = 1`, `To = 1`,
/// `OpenAfterPublish = false`; returns `true` only when the call succeeded and `output` exists.
/// Print setup comes from the sheet either way, so the window is the same page reached without
/// laying out everything below it.
fn export_page(source: &Object, output: &Path) -> bool {
    let exported = source
        .call(
            "ExportAsFixedFormat",
            &[
                ("Type", VARIANT::from(0i32)), // xlTypePDF
                ("Filename", path_variant(output)),
                ("From", VARIANT::from(1i32)),
                ("To", VARIANT::from(1i32)),
                ("OpenAfterPublish", VARIANT::from(false)),
            ],
        )
        .is_some();

    exported && output.exists()
}

/// Top-left `PAGE_MAX_ROWS` x `PAGE_MAX_COLUMNS` window of `sheet`'s used range, when that range
/// exceeds either bound; `None` when it already fits (export the sheet as-is, print areas and all)
/// or cannot be measured (any `UsedRange`/`Rows`/`Columns`/`Resize` failure).
fn used_window(sheet: &Object) -> Option<Object> {
    let used = sheet.member("UsedRange")?;
    let rows = collection_count(used.member("Rows"))?;
    let columns = collection_count(used.member("Columns"))?;

    if rows <= PAGE_MAX_ROWS && columns <= PAGE_MAX_COLUMNS {
        return None;
    }

    resize_range(
        &used,
        rows.min(PAGE_MAX_ROWS),
        columns.min(PAGE_MAX_COLUMNS),
    )
}

/// Test-only helper: run `ask` with a workbook open, adding and closing a scratch workbook only if
/// none is open.
/// CONTRACT: Excel refuses `Application.Calculation` while no workbook is open (read returns
/// nothing, write raises "Unable to set the Calculation property of the Application class"); the
/// scratch workbook is added only when `Workbooks.Count == 0` so a user's instance gets no stray
/// `Book1`, and is closed with `SaveChanges = false`. The helper restores nothing itself.
/// WHY test-only: the engine used to hold Excel in manual calculation so a page matched the
/// file's saved values, but `src/engines/office_render/tests.rs::excel_calculation_probe` measures
/// that opening recalculates anyway; the setting was removed and the helper kept for that probe
/// and its `read_saved`.
#[cfg(test)]
pub(super) fn with_a_workbook<T>(app: &Object, ask: impl FnOnce() -> T) -> T {
    let scratch = (collection_count(app.member("Workbooks")) == Some(0))
        .then(|| app.member("Workbooks"))
        .flatten()
        .and_then(|books| books.call("Add", &[]))
        .and_then(Object::from_variant);

    let answer = ask();

    if let Some(book) = scratch {
        let _ = book.call("Close", &[("SaveChanges", VARIANT::from(false))]);
    }

    answer
}

/// Whether Excel has a printer installed (`Application.ActivePrinter`).
/// CONTRACT: `true` only when the trimmed `ActivePrinter` string is non-empty and does not contain
/// `"unknown printer"`; missing/unreadable property -> `false`.
/// WHY: Excel reports `"unknown printer (check your Control Panel)"` when none is installed, so
/// the check is made before the export rather than inferred from its failure.
fn printer_installed(app: &Object) -> bool {
    app.value("ActivePrinter")
        .map(|value| value.to_string())
        .map(|name| !name.trim().is_empty() && !name.contains("unknown printer"))
        .unwrap_or(false)
}

/// First worksheet's used-range top-left, copied out via `Range.CopyPicture` and written as
/// `target.file("png")`.
/// CONTRACT: opens sheet 1's `UsedRange`, clamps it with `picture_range`, then up to
/// `PICTURE_COPY_ATTEMPTS` times calls `CopyPicture(XL_SCREEN, XL_BITMAP)`, reads `CF_DIB` from the
/// clipboard (`clipboard_dib`) and PNG-encodes it (`write_png`). `true` only when PNG write
/// succeeds; `false` if sheet/used range/measure fails or all attempts fail.
/// WHY picture: a machine with no printer cannot export a page through Excel's print pipeline;
/// copy-picture shows the top-left corner a person sees first rather than the printed layout.
/// WHY PNG (not BMP as before): flat-coloured cells encode several times smaller than the raw
/// 5-40 MB BMP and avoid rewriting a huge file on every cache miss (`write_png`).
fn copy_used_range_picture(workbook: &Object, target: &RenderTarget) -> bool {
    let Some(sheet) = workbook
        .member("Worksheets")
        .and_then(|sheets| sheets.item(1))
    else {
        return false;
    };
    let Some(used) = sheet.member("UsedRange") else {
        return false;
    };
    let (Some(rows), Some(columns)) = (
        collection_count(used.member("Rows")),
        collection_count(used.member("Columns")),
    ) else {
        return false;
    };

    let Some(range) = picture_range(&used, rows, columns) else {
        return false;
    };

    for attempt in 0..PICTURE_COPY_ATTEMPTS {
        let copied = range
            .call_args(
                "CopyPicture",
                &[VARIANT::from(XL_SCREEN), VARIANT::from(XL_BITMAP)],
            )
            .is_some();
        if copied {
            if let Some(dib) = clipboard_dib() {
                return write_png(&target.file("png"), &dib).is_ok();
            }
        }

        if attempt + 1 < PICTURE_COPY_ATTEMPTS {
            std::thread::sleep(Duration::from_millis(PICTURE_COPY_RETRY_MS));
        }
    }

    false
}

/// Top-left window of `used` clamped to `PICTURE_MAX_ROWS` x `PICTURE_MAX_COLUMNS` and cut down
/// until its `Width`/`Height` points fit `PICTURE_MAX_PIXELS_WIDTH` x `PICTURE_MAX_PIXELS_HEIGHT`.
/// CONTRACT: reads only range measurements (`Width`, `Height`), never cells, so cost is
/// independent of sheet size. Each cut scales rows/columns proportionally to the overage (not
/// halving) via `fitted_cells`, clamped to `PICTURE_MIN_ROWS.min(rows)..=rows` /
/// `PICTURE_MIN_COLUMNS.min(columns)..=columns` (a used range smaller than the minimum stays at
/// its own size and never calls `clamp` with `min > max`); stops early after
/// `PICTURE_FIT_ATTEMPTS` or when either measurement is unavailable, returning the last range.
fn picture_range(used: &Object, rows: i32, columns: i32) -> Option<Object> {
    let mut rows = rows.clamp(1, PICTURE_MAX_ROWS);
    let mut columns = columns.clamp(1, PICTURE_MAX_COLUMNS);
    let mut range = resize_range(used, rows, columns);

    for _ in 0..PICTURE_FIT_ATTEMPTS {
        let Some(current) = range.as_ref() else {
            break;
        };
        let (Some(width), Some(height)) =
            (point_size(current, "Width"), point_size(current, "Height"))
        else {
            break;
        };

        let Some((fitted_rows, fitted_columns)) = fitted_cells(rows, columns, width, height) else {
            break;
        };
        // CONTRACT: progress stops when clamping yields the same rows/columns (fitted budget
        // below one cell, or window already at its own minimum); copy the current window as it
        // stands.
        if fitted_rows == rows && fitted_columns == columns {
            break;
        }

        rows = fitted_rows;
        columns = fitted_columns;
        range = resize_range(used, rows, columns);
    }

    range
}

/// Next `(rows, columns)` fit for a `rows` x `columns` window measured at `width` x `height`
/// points: `None` when both scaled dimensions already fit `PICTURE_MAX_PIXELS_WIDTH` x
/// `PICTURE_MAX_PIXELS_HEIGHT`. Each over-budget dimension is scaled proportionally to the
/// overage and floored, then clamped to `PICTURE_MIN_ROWS.min(rows)..=rows` /
/// `PICTURE_MIN_COLUMNS.min(columns)..=columns`.
/// CONTRACT: the lower clamp bound is `min(current)` so a window smaller than `PICTURE_MIN_ROWS`
/// / `PICTURE_MIN_COLUMNS` never reaches `i32::clamp` with `min > max`; it stays at its own size
/// instead of panicking.
fn fitted_cells(rows: i32, columns: i32, width: f64, height: f64) -> Option<(i32, i32)> {
    let width_px = width * PICTURE_PIXELS_PER_POINT;
    let height_px = height * PICTURE_PIXELS_PER_POINT;
    if width_px <= PICTURE_MAX_PIXELS_WIDTH && height_px <= PICTURE_MAX_PIXELS_HEIGHT {
        return None;
    }

    let fitted_rows = if height_px > PICTURE_MAX_PIXELS_HEIGHT {
        (rows as f64 * PICTURE_MAX_PIXELS_HEIGHT / height_px).floor() as i32
    } else {
        rows
    };
    let fitted_columns = if width_px > PICTURE_MAX_PIXELS_WIDTH {
        (columns as f64 * PICTURE_MAX_PIXELS_WIDTH / width_px).floor() as i32
    } else {
        columns
    };

    Some((
        fitted_rows.clamp(PICTURE_MIN_ROWS.min(rows), rows),
        fitted_columns.clamp(PICTURE_MIN_COLUMNS.min(columns), columns),
    ))
}

/// Resize `range` to its top-left `rows` by `columns` cells via positional `Range.Resize`; `None`
/// on call failure.
fn resize_range(range: &Object, rows: i32, columns: i32) -> Option<Object> {
    range
        .call_args("Resize", &[VARIANT::from(rows), VARIANT::from(columns)])
        .and_then(Object::from_variant)
}

/// Range measurement (`Width`/`Height`) in points as `f64`; `None` if absent or non-numeric.
fn point_size(range: &Object, property: &str) -> Option<f64> {
    range
        .value(property)
        .and_then(|value| f64::try_from(&value).ok())
}

/// `Count` of a collection as `i32`; `None` if the collection or `Count` is missing/non-numeric.
fn collection_count(collection: Option<Object>) -> Option<i32> {
    collection
        .and_then(|collection| collection.value("Count"))
        .and_then(|count| i32::try_from(&count).ok())
}

/// Read the `CF_DIB` Excel just placed on the clipboard, clearing the clipboard afterwards.
fn clipboard_dib() -> Option<Vec<u8>> {
    clipboard_dib_inner(true)
}

/// Read `CF_DIB` with up to `CLIPBOARD_ATTEMPTS` tries (30 ms apart).
/// CONTRACT: when `empty` and a DIB was read, `EmptyClipboard()` runs before `CloseClipboard()`.
/// WHY empty: leaving Excel's copy on the clipboard makes Excel ask on exit whether to keep a
/// large amount of clipboard information, a modal dialog no user is present to answer.
fn clipboard_dib_inner(empty: bool) -> Option<Vec<u8>> {
    for attempt in 0..CLIPBOARD_ATTEMPTS {
        if let Some(dib) = read_clipboard_dib(empty) {
            return Some(dib);
        }
        if attempt + 1 < CLIPBOARD_ATTEMPTS {
            std::thread::sleep(Duration::from_millis(30));
        }
    }

    None
}

/// One clipboard attempt: `OpenClipboard(None)`, read `CF_DIB` (if present and non-empty), then
/// optionally `EmptyClipboard()` and always `CloseClipboard()`.
///
/// CONTRACT: `None` if `OpenClipboard` or `GetClipboardData(CF_DIB)` fails, `GlobalLock` returns
/// null, or `GlobalSize` is 0.
fn read_clipboard_dib(empty: bool) -> Option<Vec<u8>> {
    // SAFETY: `OpenClipboard` gives exclusive access until `CloseClipboard`; the HGLOBAL returned by
    // `GetClipboardData(CF_DIB)` is owned by the clipboard and must not be freed here. `GlobalLock`
    // is paired with `GlobalUnlock`; the `from_raw_parts` slice is copied into a `Vec` before
    // `GlobalUnlock`, so the pointer never escapes the lock. `size` is the allocation size from
    // `GlobalSize` and is checked `> 0`.
    unsafe {
        if OpenClipboard(None).is_err() {
            return None;
        }

        let mut dib = None;
        if let Ok(handle) = GetClipboardData(CF_DIB.0 as u32) {
            let handle = HGLOBAL(handle.0);
            let size = GlobalSize(handle);
            let pointer = GlobalLock(handle) as *const u8;
            if !pointer.is_null() {
                if size > 0 {
                    dib = Some(std::slice::from_raw_parts(pointer, size).to_vec());
                }
                let _ = GlobalUnlock(handle);
            }
        }

        // The picture is taken rather than borrowed. Leaving it on the clipboard is
        // what makes Excel ask, on its way out, whether a large amount of
        // information should stay there — a dialog no one is present to answer,
        // which holds the quit and with it the worker.
        if dib.is_some() && empty {
            let _ = EmptyClipboard();
        }

        let _ = CloseClipboard();
        dib
    }
}

/// Decode a clipboard `CF_DIB`, encode it as PNG and write it to `path`.
/// CONTRACT: prepends the 14-byte `BITMAPFILEHEADER` (`BM`, file size, reserved 0/0, pixel offset
/// from `dib_pixel_offset` or 54) to make a BMP the image decoder accepts; decode uses
/// `image_decode_limits()`; the temp file is `path.with_extension("png.writing")` and is renamed
/// to `path` only after a complete write (`take_render` removes any leftover `.png.writing`).
/// WHY PNG: flat-coloured cell screenshots compress far smaller than the 5-40 MB BMP, saving cache
/// space and read-back time.
fn write_png(path: &Path, dib: &[u8]) -> std::io::Result<()> {
    let offset = dib_pixel_offset(dib).unwrap_or(54);
    let mut file = Vec::with_capacity(dib.len() + 14);
    file.extend_from_slice(b"BM");
    file.extend_from_slice(&((dib.len() + 14) as u32).to_le_bytes());
    file.extend_from_slice(&0u16.to_le_bytes()); // reserved
    file.extend_from_slice(&0u16.to_le_bytes()); // reserved
    file.extend_from_slice(&offset.to_le_bytes());
    file.extend_from_slice(dib);

    // INVARIANT: decode under `image_decode_limits()` (`decode_budget_bytes()` max_alloc); the
    // bytes arrive through the shared clipboard, not from a file this app wrote.
    let mut reader = image::ImageReader::new(std::io::Cursor::new(&file)).with_guessed_format()?;
    reader.limits(image_decode_limits());
    let picture = reader.decode().map_err(picture_error)?;

    let mut png = Vec::new();
    picture
        .write_to(&mut std::io::Cursor::new(&mut png), image::ImageFormat::Png)
        .map_err(picture_error)?;

    let writing = path.with_extension("png.writing");
    std::fs::write(&writing, &png)?;
    std::fs::rename(&writing, path)
}

/// Wrap an image decode/encode error as `io::ErrorKind::InvalidData`; callers treat it like a
/// copy failure (no page) via `copy_used_range_picture` returning `false`.
fn picture_error(error: image::ImageError) -> std::io::Error {
    std::io::Error::new(std::io::ErrorKind::InvalidData, error)
}

/// Byte offset where a `CF_DIB`'s pixels start: `14 + biSize + palette_entries * 4`.
/// UNIT: byte offsets; little-endian `BITMAPINFOHEADER` fields read: `biSize` at 0..4 (must be
/// `40..=dib.len()`), `biBitCount` u16 at 14..16, `biClrUsed` u32 at 32..36. Palette entries are
/// `biClrUsed` when non-zero, else `1 << biBitCount` for `biBitCount <= 8`, else 0; 4 bytes each.
/// CONTRACT: `None` when the DIB is too short for a field, `biSize` is outside `40..=len`, the
/// `14 + biSize + palette_entries * 4` arithmetic overflows `u32` (hostile `biClrUsed`), or the
/// resulting offset lies past `dib.len()`; callers fall back to the 54-byte header (`write_png`).
fn dib_pixel_offset(dib: &[u8]) -> Option<u32> {
    let header = u32::from_le_bytes(dib.get(0..4)?.try_into().ok()?) as usize;
    if header < 40 || header > dib.len() {
        return None;
    }

    let bit_count = u16::from_le_bytes(dib.get(14..16)?.try_into().ok()?) as u32;
    let used_colors = u32::from_le_bytes(dib.get(32..36)?.try_into().ok()?);
    let palette_entries = if bit_count <= 8 {
        if used_colors != 0 {
            used_colors
        } else {
            1u32 << bit_count
        }
    } else {
        0
    };

    let header_offset = u32::try_from(header).ok()?.checked_add(14)?;
    let palette_bytes = palette_entries.checked_mul(4)?;
    let offset = header_offset.checked_add(palette_bytes)?;
    (offset as usize <= dib.len()).then_some(offset)
}

/// Export slide 1 of a PowerPoint deck as `target.file("png")` at `slide_export_size`
/// dimensions.
/// CONTRACT: hidden read-only open (`WithWindow = 0`); `Slides.Item(1).Export` with
/// `FilterName = "PNG"`, `ScaleWidth`/`ScaleHeight` from `slide_export_size`; `false` if open, slide
/// lookup or export fails.
pub(super) fn render_powerpoint(
    app: &Object,
    source: &Path,
    target: &RenderTarget,
    width: u32,
    height: u32,
) -> bool {
    let Some(presentations) = app.member("Presentations") else {
        return false;
    };
    let opened = presentations.call(
        "Open",
        &[
            ("FileName", path_variant(source)),
            ("ReadOnly", VARIANT::from(-1i32)), // msoTrue
            ("Untitled", VARIANT::from(0i32)),  // msoFalse
            ("WithWindow", VARIANT::from(0i32)),
        ],
    );
    let Some(presentation) = opened.and_then(Object::from_variant) else {
        return false;
    };

    // WHY PNG slide 1: `Slide.Export` writes only slide 1, unlike the deck PDF
    // (`render_powerpoint_whole`). GOTCHA: `Slides` exposes `Item` as a method in PowerPoint
    // ("member not found" when asked as a property); `com::Object::item` tries property-get and
    // method (`src/engines/office_render/com.rs::Object::item`).
    let rendered = presentation
        .member("Slides")
        .and_then(|slides| slides.item(1))
        .map(|slide| {
            let (export_width, export_height) = slide_export_size(&presentation, width, height);
            slide
                .call(
                    "Export",
                    &[
                        ("FileName", path_variant(&target.file("png"))),
                        ("FilterName", VARIANT::from("PNG")),
                        ("ScaleWidth", VARIANT::from(export_width)),
                        ("ScaleHeight", VARIANT::from(export_height)),
                    ],
                )
                .is_some()
        })
        .unwrap_or(false);

    let _ = presentation.call("Close", &[]);
    rendered
}

/// Export the whole PowerPoint deck as one PDF for a pin's Full Mode viewer.
/// CONTRACT: hidden read-only open (`WithWindow = 0`); `Presentation.SaveCopyAs` with
/// `FileFormat = 32` (`ppSaveAsPDF`); if that returns `None`, falls back to `Presentation.SaveAs`
/// with the same `FileFormat`. Writes every slide, unlike `Slide.Export` (slide 1 only).
/// WHY not `Presentation.ExportAsFixedFormat`: measured to reject these late-bound arguments with
/// a type mismatch; `SaveCopyAs` writes a PDF copy without modifying the open presentation.
pub(super) fn render_powerpoint_whole(app: &Object, source: &Path, target: &RenderTarget) -> bool {
    let Some(presentations) = app.member("Presentations") else {
        return false;
    };
    let opened = presentations.call(
        "Open",
        &[
            ("FileName", path_variant(source)),
            ("ReadOnly", VARIANT::from(-1i32)), // msoTrue
            ("Untitled", VARIANT::from(0i32)),  // msoFalse
            ("WithWindow", VARIANT::from(0i32)),
        ],
    );
    let Some(presentation) = opened.and_then(Object::from_variant) else {
        return false;
    };

    let output = target.file("pdf");
    let save_copy = presentation
        .call(
            "SaveCopyAs",
            &[
                ("FileName", path_variant(&output)),
                ("FileFormat", VARIANT::from(32i32)), // ppSaveAsPDF
            ],
        )
        .is_some();
    let rendered = save_copy
        || presentation
            .call(
                "SaveAs",
                &[
                    ("FileName", path_variant(&output)),
                    ("FileFormat", VARIANT::from(32i32)), // ppSaveAsPDF
                ],
            )
            .is_some();

    let _ = presentation.call("Close", &[]);
    rendered
}

/// Read a numeric automation `VARIANT` as `f32` (`f64::try_from` then cast); `None` if not numeric.
/// WHY: PowerPoint records `SlideWidth`/`SlideHeight` as single-precision; automation can return
/// either numeric type.
fn single_of(value: &VARIANT) -> Option<f32> {
    f64::try_from(value).ok().map(|value| value as f32)
}

/// Slide export width for a preview box `width`: `width.clamp(MIN_SLIDE_EXPORT_WIDTH,
/// MAX_SLIDE_EXPORT_WIDTH)` (640..=1920 px).
/// WHY: prevents poster-sized PNGs on huge displays and keeps small preview boxes legible.
/// XREF: used by `slide_export_size` and `src/engines/office_render/worker.rs::page_is_narrower_than`.
pub(super) fn slide_export_width(width: u32) -> u32 {
    width.clamp(MIN_SLIDE_EXPORT_WIDTH, MAX_SLIDE_EXPORT_WIDTH)
}

/// Export size `(width, height)` for slide 1: bounded `slide_export_width(width)` and height from
/// the slide's aspect ratio (`PageSetup.SlideHeight / PageSetup.SlideWidth`), or from the preview
/// box (`height / width`) when either setup dimension is missing or `<= 1.0`. Height is rounded
/// and at least `1`.
fn slide_export_size(presentation: &Object, width: u32, height: u32) -> (i32, i32) {
    let export_width = slide_export_width(width) as i32;

    let slide_width = presentation
        .member("PageSetup")
        .and_then(|setup| setup.value("SlideWidth"))
        .and_then(|value| single_of(&value))
        .filter(|value| *value > 1.0);
    let slide_height = presentation
        .member("PageSetup")
        .and_then(|setup| setup.value("SlideHeight"))
        .and_then(|value| single_of(&value))
        .filter(|value| *value > 1.0);

    let ratio = match (slide_width, slide_height) {
        (Some(slide_width), Some(slide_height)) => slide_height / slide_width,
        _ => height.max(1) as f32 / width.max(1) as f32,
    };

    (
        export_width,
        ((export_width as f32 * ratio).round() as i32).max(1),
    )
}

// -------------------------------------------------------------- the sources

/// Document path handed to Office, and whether it is a temp copy made for this render.
/// CONTRACT: `new` takes `plain_path(source)` (strips `\\?\` / `\\?\UNC\`), and copies to the
/// scratch folder when the plain path is `>= MAX_OFFICE_PATH` chars or `has_zone_identifier`
/// reports a `Zone.Identifier` stream (Word/Excel open those in Protected View, where export is
/// refused). If the copy fails, falls back to the plain path with `copy = false`.
/// WHY copy: Office cannot open verbatim long paths, and a copy avoids locking the user's file.
/// INVARIANT: callers must call `cleanup()` after the render; a temp copy otherwise lingers
/// until startup `discard_leftovers`.
pub(super) struct PreparedSource {
    pub(super) path: PathBuf,
    copy: bool,
}

impl PreparedSource {
    pub(super) fn new(source: &Path) -> Self {
        let plain = plain_path(source);

        if plain.chars().count() < MAX_OFFICE_PATH && !has_zone_identifier(&plain) {
            return Self {
                path: PathBuf::from(plain),
                copy: false,
            };
        }

        match copy_to_temp(&plain) {
            Some(path) => Self { path, copy: true },
            None => Self {
                path: PathBuf::from(plain),
                copy: false,
            },
        }
    }

    pub(super) fn cleanup(&self) {
        if self.copy {
            let _ = std::fs::remove_file(&self.path);
        }
    }
}

/// Whether `path` carries an NTFS `Zone.Identifier` alternate data stream (downloaded file).
/// WHY: Word/Excel open zone-marked files in Protected View, where `ExportAsFixedFormat` is refused.
/// UNIT: `path` is the plain path; the check appends `:Zone.Identifier` and stats it.
pub(super) fn has_zone_identifier(path: &str) -> bool {
    std::fs::metadata(format!("{path}:Zone.Identifier")).is_ok()
}

/// Copy `source` into `scratch_folder` as `render-<pid>-<counter>.<ext>`; `None` on any I/O error.
/// INVARIANT: counter is per process (`AtomicU32`), so concurrent renders never collide; leftover
/// copies are cleared at startup by `document_cache::discard_leftovers`.
fn copy_to_temp(source: &str) -> Option<PathBuf> {
    static COUNTER: AtomicU32 = AtomicU32::new(0);

    let folder = scratch_folder();
    std::fs::create_dir_all(&folder).ok()?;

    let extension = Path::new(source)
        .extension()
        .and_then(|extension| extension.to_str())
        .unwrap_or("bin");
    let name = format!(
        "render-{}-{}.{extension}",
        std::process::id(),
        COUNTER.fetch_add(1, Ordering::Relaxed)
    );
    let target = folder.join(name);

    std::fs::copy(source, &target).ok()?;
    Some(target)
}

// ---------------------------------------------------------- the scratch file

/// Scratch folder for render targets, `PreparedSource` copies and `condensed-*` files:
/// `document_cache::temp_folder()` (this app's temp root; kept pages live in its `document/` and
/// `image/` subfolders).
/// WHY: Office export calls take a file name, not a stream, so a page must land on disk before
/// being read back.
/// GOTCHA: loose files here are removed at startup by `document_cache::discard_leftovers`;
/// `take_render` and `PreparedSource::cleanup` remove their files right after use.
fn scratch_folder() -> PathBuf {
    document_cache::temp_folder()
}

/// Per-render output location: `file(extension)` is `<folder>/<stem>.<extension>`.
/// CONTRACT: extension is chosen by the renderer (PDF for exported pages/whole documents, PNG for
/// slides and workbook pictures); `stem` is unique per `render_target` call.
pub(super) struct RenderTarget {
    folder: PathBuf,
    stem: String,
}

impl RenderTarget {
    pub(super) fn file(&self, extension: &str) -> PathBuf {
        self.folder.join(format!("{}.{extension}", self.stem))
    }
}

/// New `RenderTarget` under `scratch_folder()` with unique stem `page-<pid>-<counter>`.
/// CONTRACT: `None` if creating the scratch folder fails; per-process counter makes a leftover
/// from a killed render distinct from a later render's output.
pub(super) fn render_target() -> Option<RenderTarget> {
    static COUNTER: AtomicU32 = AtomicU32::new(0);

    let folder = scratch_folder();
    std::fs::create_dir_all(&folder).ok()?;

    Some(RenderTarget {
        folder,
        stem: format!(
            "page-{}-{}",
            std::process::id(),
            COUNTER.fetch_add(1, Ordering::Relaxed)
        ),
    })
}

/// Read and delete a render's output from `target`, returning `(PageKind, bytes)`.
/// CONTRACT: checks `[PageKind::Pdf, PageKind::Png]` in that order; prefers the first file that
/// exists, reads within `decode_budget_bytes()` (`read_within_budget`), and accepts it only if
/// non-empty and readable. Every candidate file present is removed whether or not accepted (empty,
/// unreadable or over-budget output is not left for the next attempt). Also removes any leftover
/// `.png.writing` from `write_png`. Returns `None` if no candidate yields bytes.
pub(super) fn take_render(target: &RenderTarget) -> Option<(PageKind, Vec<u8>)> {
    let mut taken = None;

    // Kinds written today: `Pdf` (Word/Excel/PowerPoint export) and `Png` (slide export and
    // workbook picture via `write_png`). `PageKind::Bmp` is legacy and never written here;
    // leftovers in temp are cleared at startup by `document_cache::discard_leftovers`.
    for kind in [PageKind::Pdf, PageKind::Png] {
        let path = target.file(kind.extension());
        if std::fs::metadata(&path).is_err() {
            continue;
        }

        // CONTRACT: read within `decode_budget_bytes()`; an over-budget export is treated as if
        // the render produced nothing (file is still removed).
        let bytes = read_within_budget(&path);
        let _ = std::fs::remove_file(&path);

        if taken.is_none() {
            if let Some(bytes) = bytes {
                if !bytes.is_empty() {
                    taken = Some((kind, bytes));
                }
            }
        }
    }

    // GOTCHA: `write_png` stages at `<stem>.png.writing` then renames; a process killed mid-write
    // leaves that partial file, removed here (`target.file("png.writing")` == `<stem>.png.writing`).
    let _ = std::fs::remove_file(target.file("png.writing"));

    taken
}

#[cfg(test)]
mod picture_tests {
    use super::{dib_pixel_offset, fitted_cells};

    /// Regression: a used range with fewer rows/columns than the picture minimums that still
    /// exceeds the pixel budget must stay at its own size instead of panicking in `i32::clamp`
    /// (`min > max`).
    #[test]
    fn small_over_budget_windows_never_panic_on_clamp() {
        assert_eq!(fitted_cells(2, 2, 2000.0, 2000.0), Some((2, 2)));
        assert_eq!(fitted_cells(1, 1, 4000.0, 4000.0), Some((1, 1)));
        // Rows below the minimum (4); columns above the minimum (3).
        assert_eq!(fitted_cells(2, 14, 4000.0, 3000.0), Some((2, 3)));
        // Columns below the minimum (3); rows above the minimum (4).
        assert_eq!(fitted_cells(10, 2, 4000.0, 400.0), Some((10, 2)));
    }

    /// A normal over-budget window still scales each dimension proportionally to the budget and
    /// keeps the minimums.
    #[test]
    fn a_normal_window_scales_towards_the_pixel_budget() {
        assert_eq!(fitted_cells(40, 14, 2000.0, 1400.0), Some((15, 4)));
        assert_eq!(fitted_cells(40, 14, 4000.0, 10.0), Some((40, 3)));
    }

    #[test]
    fn a_window_within_the_pixel_budget_needs_no_cut() {
        assert_eq!(fitted_cells(4, 3, 100.0, 100.0), None);
    }

    fn dib(bit_count: u16, used_colors: u32) -> Vec<u8> {
        let mut dib = vec![0u8; 40];
        dib[0..4].copy_from_slice(&40u32.to_le_bytes());
        dib[14..16].copy_from_slice(&bit_count.to_le_bytes());
        dib[32..36].copy_from_slice(&used_colors.to_le_bytes());
        dib
    }

    /// Regression: a hostile `biClrUsed` must return `None`, not overflow `palette_entries * 4`
    /// (debug panic / release wrap).
    #[test]
    fn hostile_palette_counts_return_none_instead_of_overflowing() {
        for used in [0x4000_0000u32, 0x3FFF_FFFF, u32::MAX] {
            let bytes = dib(8, used);
            assert_eq!(
                dib_pixel_offset(&bytes),
                None,
                "biClrUsed = {used:#x} must not overflow"
            );
        }
    }

    #[test]
    fn a_well_formed_dib_reports_the_pixel_offset() {
        // 8-bit with 16 palette entries: 14 + 40 + 16 * 4 = 118.
        let mut bytes = dib(8, 16);
        bytes.resize(118, 0);
        assert_eq!(dib_pixel_offset(&bytes), Some(118));

        // `biClrUsed == 0` falls back to `1 << biBitCount` (4-bit: 16 entries -> 118).
        let mut defaulted = dib(4, 0);
        defaulted.resize(118, 0);
        assert_eq!(dib_pixel_offset(&defaulted), Some(118));

        // 24-bit and above carry no palette: 14 + 40 = 54.
        let mut true_color = dib(24, 0);
        true_color.resize(54, 0);
        assert_eq!(dib_pixel_offset(&true_color), Some(54));

        // An offset past the DIB's own bytes is rejected.
        assert_eq!(dib_pixel_offset(&dib(8, 16)), None);
        // `biSize` outside `40..=len` is rejected.
        assert_eq!(dib_pixel_offset(&[0; 39]), None);
    }
}
