use super::*;

/// Call `worker::render_request` directly (no worker thread/queue) with the current
/// `WORKER_GENERATION`, so `is_current_worker(generation)` passes; these tests exercise the
/// render, not the worker.
fn render_here(engines: &mut Engines, request: &RenderRequest) -> RenderOutcome {
    render_request(engines, request, WORKER_GENERATION.load(Ordering::Acquire))
}

/// Write a dummy source to `<temp>/rust-hover-preview-office-tests/documents/<name>`.
/// Names must be distinct per test: the cache key hashes the path
/// (`src/engines/document_cache.rs::key`).
fn document(name: &str) -> PathBuf {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-office-tests")
        .join("documents");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let path = folder.join(name);
    std::fs::write(&path, b"a document").expect("a written document");

    path
}

/// `page_is_narrower_than` is true only for a PNG that is not a workbook picture and whose
/// cached export width is below `slide_export_width(width)` (clamped to `MAX_SLIDE_EXPORT_WIDTH`).
/// CONTRACT: a 1280-wide slide asks again for 1920/3840 boxes, not for 1200; a slide stored
/// at the 1920 cap never asks again; a workbook's picture (used-range PNG) never asks again.
#[test]
fn asks_for_a_slide_again_when_a_wider_display_wants_one() {
    let source = document("wider.pptx");
    let deck = document_cache::store(
        &source,
        OfficeEngine::MicrosoftOffice.as_str(),
        PageKind::Png,
        &picture_bytes(1280, 720),
    )
    .expect("a kept slide");

    assert!(
        page_is_narrower_than(&source, &deck, 1920),
        "a wider box replaces the page"
    );
    assert!(
        page_is_narrower_than(&source, &deck, 3840),
        "and a display larger than a slide is ever exported for asks for the widest one"
    );
    assert!(
        !page_is_narrower_than(&source, &deck, 1200),
        "a box the page already fills does not"
    );

    let at_the_cap = document_cache::store(
        &source,
        OfficeEngine::MicrosoftOffice.as_str(),
        PageKind::Png,
        &picture_bytes(MAX_SLIDE_EXPORT_WIDTH, 1080),
    )
    .expect("a kept slide");

    assert!(
        !page_is_narrower_than(&source, &at_the_cap, 3840),
        "a page already at the cap is not asked for again"
    );

    // A workbook's picture is the other PNG a family draws: used-range PNG at the range's own
    // size, not an export sized for the box (`page_is_workbook_picture`), so a larger display
    // never asks for another render.
    let workbook = document("wider.xlsx");
    let picture = document_cache::store(
        &workbook,
        OfficeEngine::MicrosoftOffice.as_str(),
        PageKind::Png,
        &picture_bytes(800, 600),
    )
    .expect("a kept picture");

    assert!(
        !page_is_narrower_than(&workbook, &picture, 3840),
        "a workbook's picture is not asked for again for a larger display"
    );

    let _ = std::fs::remove_file(&workbook);
    let _ = std::fs::remove_file(&source);
}

/// Uniform RGBA PNG bytes (10, 20, 30, 255) at `width` x `height`; the same PNG kind a slide
/// export and a workbook's picture (`write_png`) store.
fn picture_bytes(width: u32, height: u32) -> Vec<u8> {
    let mut written = std::io::Cursor::new(Vec::new());
    image::RgbaImage::from_pixel(width, height, image::Rgba([10, 20, 30, 255]))
        .write_to(&mut written, image::ImageFormat::Png)
        .expect("a written slide");

    written.into_inner()
}

/// Manual probe (ignored; starts installed Office): for each family prints processes before,
/// creates one `Engine`, prints `attached`/`owned_pids`, drops it, sleeps 3 s and prints
/// processes after. No assertions.
#[test]
#[ignore = "starts the installed Office"]
fn engine_lifecycle_probe() {
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }

    for app_kind in [OfficeApp::Word, OfficeApp::Excel, OfficeApp::PowerPoint] {
        println!("\n--- {app_kind:?} ---");
        println!(
            "before: {:?}",
            engine_processes::processes_named(app_kind.image_name())
        );

        let Some(engine) = Engine::create(app_kind) else {
            println!("created: no");
            continue;
        };
        println!(
            "created: attached={} owned_pids={:?}",
            engine.attached, engine.owned_pids
        );

        drop(engine);
        std::thread::sleep(Duration::from_secs(3));
        println!(
            "after: {:?}",
            engine_processes::processes_named(app_kind.image_name())
        );
    }
}

/// An unreadable kept page is dropped by the preview side
/// (`src/readers/office_preview.rs::usable_page` via `source_kind`/`measure`), so the document
/// is rendered again instead of every hover showing a frame that fails to decode.
#[test]
fn forgets_a_page_it_cannot_read() {
    use crate::readers::office_preview::{measure, source_kind, SourceKind};

    // This tier's page is the subject; pin `config.office_engine = MicrosoftOffice` so
    // `page_engine` selects the tier when Office is installed
    // (`src/formats/office_formats.rs::page_engine`).
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.office_engine = crate::config::config::OfficeEngine::MicrosoftOffice;
    }

    // The engine choice is read through the latched snapshot once one exists, so latch the
    // pin above (`src/config/config/engines_in_effect.rs::latch_engines`).
    crate::config::config::latch_engines();

    let source = document("held.xlsx");

    // A readable workbook PNG is a page with a measurable size (`measure` reads the kept
    // 2x2 page), but `source_kind` reports `Raster`: `page_is_workbook_picture` says a
    // workbook picture is not enlarged.
    document_cache::store(
        &source,
        OfficeEngine::MicrosoftOffice.as_str(),
        PageKind::Png,
        &picture_bytes(2, 2),
    )
    .expect("a kept page");
    assert_eq!(measure(&source), Some((2, 2)), "a page that can be read");
    assert_eq!(source_kind(&source), SourceKind::Raster);

    // Unreadable PNG: `usable_page` forgets the kept page (`document_cache::forget`), so
    // `source_kind` is `None` and `held_page` is `None` (a re-render is needed).
    document_cache::store(
        &source,
        OfficeEngine::MicrosoftOffice.as_str(),
        PageKind::Png,
        b"not a picture at all",
    )
    .expect("a kept page");
    assert_eq!(source_kind(&source), SourceKind::None, "nothing to draw");
    assert!(held_page(&source).is_none(), "the broken page is gone");

    let _ = std::fs::remove_file(&source);
}

/// Downloaded files carry a `Zone.Identifier` alternate data stream, which puts Word/Excel
/// into Protected View and blocks export; `src/engines/office_render/renderers.rs::PreparedSource::new`
/// copies such files (and paths >= `MAX_OFFICE_PATH` chars) to temp, and the copy loses the
/// stream. A short path with no zone stream is used in place (no copy).
#[test]
fn sees_a_zone_identifier() {
    // Per-module subfolder: tests run in parallel and must not clear each other's fixtures.
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-office-tests")
        .join("zones");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let path = folder.join("marked.docx");
    std::fs::write(&path, b"a document").expect("a written document");
    let plain = path.to_string_lossy().to_string();
    assert!(!has_zone_identifier(&plain), "nothing marks it yet");

    // The ADS Windows writes beside a downloaded file (`<path>:Zone.Identifier`):
    // `[ZoneTransfer] ZoneId=3` (internet zone).
    std::fs::write(
        format!("{plain}:Zone.Identifier"),
        b"[ZoneTransfer]\r\nZoneId=3\r\n",
    )
    .expect("a written stream");
    assert!(has_zone_identifier(&plain), "the stream is seen");

    let _ = std::fs::remove_file(&path);
}

/// Manual probe (ignored; starts installed Office): renders paths from `RHP_OFFICE_PROBE`
/// (split on `;`) through `worker::render_request` directly (`render_here`; no worker
/// thread/slot), then measures and draws the page in a spawned MTA thread. Prints outcome,
/// engine pids, `last_failure`, held page and draw result. Example (PowerShell):
/// `$env:RHP_OFFICE_PROBE = "docs\one.xlsx;docs\two.xls"`
/// `cargo test -- --ignored --nocapture office_render_probe`
#[test]
#[ignore = "starts the installed Office"]
fn office_render_probe() {
    // Pin `config.office_engine = MicrosoftOffice` so `page_engine` selects this tier for
    // the later measure/draw (`src/formats/office_formats.rs::page_engine`).
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.office_engine = crate::config::config::OfficeEngine::MicrosoftOffice;
    }

    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }

    let Ok(list) = std::env::var("RHP_OFFICE_PROBE") else {
        println!("set RHP_OFFICE_PROBE to one or more paths, separated by ';'");
        return;
    };

    for path in list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
    {
        let path = PathBuf::from(path);
        println!("\n--- {} ---", path.display());
        println!(
            "exists: {} container: {:?} engine: {:?}",
            path.exists(),
            container_kind(&path),
            app_for(&path)
        );

        let mut engines = Engines::new();
        let request = RenderRequest {
            source: path.clone(),
            width: 1280,
            height: 800,
            generation: 1,
            requested: Instant::now(),
        };

        let started = Instant::now();
        let outcome = render_here(&mut engines, &request);
        println!(
            "rendered: {} in {:?}",
            outcome == RenderOutcome::Rendered,
            started.elapsed()
        );
        match app_for(&path).and_then(|app_kind| engines.get(app_kind)) {
            Some(engine) => println!(
                "engine: attached={} owned_pids={:?}",
                engine.attached, engine.owned_pids
            ),
            None => println!("engine: none"),
        }
        println!(
            "last failure: {}",
            last_failure().unwrap_or_else(|| "none recorded".to_string())
        );
        match held_page(&path) {
            Some(page) => println!(
                "page: {:?} ({} bytes)",
                page.kind,
                std::fs::metadata(&page.path)
                    .map(|metadata| metadata.len())
                    .unwrap_or(0)
            ),
            None => println!("page: none"),
        }

        // The hover's second half on a separate MTA thread (`initialize_apartment` is
        // `COINIT_MULTITHREADED`): measure the kept page, then draw it at 1200x900. This
        // thread stays STA for the COM automation above.
        let drawing = path.clone();
        let (measured, drawn) = std::thread::spawn(move || {
            crate::readers::pdf_preview::initialize_apartment();
            let measured = crate::readers::office_preview::measure(&drawing);
            let drawn = crate::readers::office_preview::render(&drawing, 1200, 900, None);
            (measured, drawn)
        })
        .join()
        .expect("the drawing thread");

        println!("measured: {measured:?}");
        match drawn {
            Some((pixels, width, height)) => {
                println!("drawn: {width}x{height} ({} pixels)", pixels.len() / 4)
            }
            None => println!("drawn: nothing"),
        }

        engines.drop_all();
    }
}

/// Write a minimal sample of `app_kind` at `path` via Office automation: Word empty document,
/// Excel 3x2 table on sheet 1, PowerPoint one slide.
fn write_sample(app_kind: OfficeApp, path: &Path) -> Option<()> {
    let app = Object::create(app_kind.prog_id())?;
    // Match the engine's render hygiene (`alerts_off`): without `DisplayAlerts` off the
    // fixture can block on a dialog nobody answers.
    let _ = app.set("DisplayAlerts", alerts_off(app_kind));

    let collection = app.member(match app_kind {
        OfficeApp::Word => "Documents",
        OfficeApp::Excel => "Workbooks",
        OfficeApp::PowerPoint => "Presentations",
    })?;
    let document = Object::from_variant(collection.call("Add", &[])?)?;

    match app_kind {
        OfficeApp::Word => {}
        OfficeApp::Excel => {
            if let Some(sheet) = document
                .member("Worksheets")
                .and_then(|sheets| sheets.item(1))
            {
                for (cell, value) in [
                    ("A1", "Item"),
                    ("B1", "Qty"),
                    ("A2", "Widget"),
                    ("B2", "3"),
                    ("A3", "Gadget"),
                    ("B3", "7"),
                ] {
                    if let Some(range) = sheet
                        .call_args("Range", &[VARIANT::from(cell)])
                        .and_then(Object::from_variant)
                    {
                        let _ = range.set("Value2", VARIANT::from(value));
                    }
                }
            }
        }
        OfficeApp::PowerPoint => {
            if let Some(slides) = document.member("Slides") {
                let _ = slides.call_args(
                    "Add",
                    &[VARIANT::from(1i32), VARIANT::from(1i32)], // index, layout
                );
            }
        }
    }

    let saved = match app_kind {
        OfficeApp::Word => document.call(
            "SaveAs2",
            &[
                ("FileName", path_variant(path)),
                ("FileFormat", VARIANT::from(12i32)), // wdFormatXMLDocument
            ],
        ),
        OfficeApp::Excel => document.call(
            "SaveAs",
            &[
                ("Filename", path_variant(path)),
                ("FileFormat", VARIANT::from(51i32)), // xlOpenXMLWorkbook
            ],
        ),
        OfficeApp::PowerPoint => document.call(
            "SaveAs",
            &[
                ("FileName", path_variant(path)),
                ("Format", VARIANT::from(24i32)), // ppSaveAsOpenXMLPresentation
            ],
        ),
    };

    let _ = document.call("Close", &[("SaveChanges", VARIANT::from(false))]);
    let _ = app.call("Quit", &[]);

    saved.map(|_| ())
}

/// Manual probe (ignored; starts installed Office): writes one sample per family under
/// `COMMANDCODE_SCRATCHPAD/office-smoke-test` (or temp), renders it through
/// `worker::render_request` directly, prints state before/after render, and draws the page
/// on a spawned MTA thread.
/// `cargo test -- --ignored --nocapture office_render_smoke_test`.
#[test]
#[ignore = "starts the installed Office and writes sample documents"]
fn office_render_smoke_test() {
    // Pin `config.office_engine = MicrosoftOffice` so `page_engine` selects this tier for
    // the measure/draw below (`src/formats/office_formats.rs::page_engine`).
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.office_engine = crate::config::config::OfficeEngine::MicrosoftOffice;
    }

    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }

    let folder = std::env::var_os("COMMANDCODE_SCRATCHPAD")
        .map(PathBuf::from)
        .unwrap_or_else(std::env::temp_dir)
        .join("office-smoke-test");
    std::fs::create_dir_all(&folder).expect("a scratch folder");

    for (app_kind, name) in [
        (OfficeApp::Word, "sample.docx"),
        (OfficeApp::Excel, "sample.xlsx"),
        (OfficeApp::PowerPoint, "sample.pptx"),
    ] {
        println!("\n--- {name} ---");
        let path = folder.join(name);
        let _ = std::fs::remove_file(&path);

        let started = Instant::now();
        match write_sample(app_kind, &path) {
            Some(()) => println!("written: {} in {:?}", path.display(), started.elapsed()),
            None => {
                println!(
                    "written: no ({})",
                    last_failure().unwrap_or_else(|| "no failure recorded".to_string())
                );
                continue;
            }
        }

        // Pre-render state: `source_kind` is `None`; `measure` yields `WAITING_BOX` (36 px
        // spinner box) while rendering, and `default_page_size` is the family fallback box.
        println!(
            "before a render: source {:?}, spinner box {}, render box {:?}",
            crate::readers::office_preview::source_kind(&path),
            crate::readers::office_preview::WAITING_BOX,
            crate::formats::office_formats::default_page_size(&path)
        );

        let mut engines = Engines::new();
        let request = RenderRequest {
            source: path.clone(),
            width: 1280,
            height: 800,
            generation: 1,
            requested: Instant::now(),
        };
        let started = Instant::now();
        let outcome = render_here(&mut engines, &request);
        println!(
            "rendered: {} in {:?}",
            outcome == RenderOutcome::Rendered,
            started.elapsed()
        );

        // `Engine.attached`: a user instance is never hidden, quit or ended; `owned_pids` are
        // processes this app started.
        match engines.get(app_kind) {
            Some(engine) => println!(
                "engine: attached={} owned_pids={:?}",
                engine.attached, engine.owned_pids
            ),
            None => println!("engine: none"),
        }

        if outcome != RenderOutcome::Rendered {
            println!(
                "last failure: {}",
                last_failure().unwrap_or_else(|| "none recorded".to_string())
            );
        }
        match held_page(&path) {
            Some(page) => println!(
                "held page: {:?} ({} bytes)",
                page.kind,
                std::fs::metadata(&page.path)
                    .map(|metadata| metadata.len())
                    .unwrap_or(0)
            ),
            None => println!("held page: none"),
        }

        // Draw on a separate MTA thread (`pdf_preview::initialize_apartment` = MTA): this
        // thread is STA for Office automation, and a WinRT wait on an STA without a message
        // pump deadlocks.
        let drawing = path.clone();
        let started = Instant::now();
        let drawn = std::thread::spawn(move || {
            crate::readers::pdf_preview::initialize_apartment();
            crate::readers::office_preview::render(&drawing, 800, 600, None)
        })
        .join()
        .ok()
        .flatten();

        match drawn {
            Some((pixels, width, height)) => println!(
                "drawn: {width}x{height}, {} pixels, in {:?}",
                pixels.len() / 4,
                started.elapsed()
            ),
            None => println!("drawn: nothing, in {:?}", started.elapsed()),
        }

        engines.drop_all();
    }
}

/// `whole_supported` is `app_for(path).is_some()` (`src/engines/office_render/worker.rs`):
/// Word/Excel/PowerPoint extension families only; `.txt`/`.pdf` are not.
#[test]
fn whole_export_covers_every_office_family() {
    for name in [
        "a.doc", "a.docx", "a.docm", "a.dot", "a.xls", "a.xlsx", "a.xlsm", "a.xltx", "a.ppt",
        "a.pptx", "a.pps",
    ] {
        assert!(
            whole_supported(Path::new(name)),
            "{name} has a whole document exported for a pin"
        );
    }
    for name in ["notes.txt", "page.pdf"] {
        assert!(
            !whole_supported(Path::new(name)),
            "{name} is not an Office document"
        );
    }
}

/// Whole-document artifact lives under `document_cache::whole_engine` (`<engine>-full`),
/// separate from the hover page key: storing/forgetting one never affects the other; a
/// refusal is per-key (`document_cache::refuse`).
#[test]
fn keeps_the_whole_document_apart_from_the_hover_page() {
    let source = document("whole-held.doc");
    let whole_key = document_cache::whole_engine(OfficeEngine::MicrosoftOffice.as_str());

    assert!(
        held_whole_page(&source).is_none(),
        "nothing whole is held before a pin asks"
    );

    let first = document_cache::store(
        &source,
        OfficeEngine::MicrosoftOffice.as_str(),
        PageKind::Pdf,
        b"%PDF-1.7 the first page",
    )
    .expect("a kept hover page");
    assert!(
        held_whole_page(&source).is_none(),
        "the hover's first page is not the whole document"
    );

    let whole = document_cache::store(
        &source,
        &whole_key,
        PageKind::Pdf,
        b"%PDF-1.7 the whole document",
    )
    .expect("a kept whole document");
    assert_eq!(
        held_whole_page(&source).expect("the whole document").path,
        whole.path
    );
    assert_eq!(
        held_page(&source).expect("the hover page still").path,
        first.path,
        "keeping the whole document leaves the hover's page untouched"
    );

    document_cache::forget(&source, &whole_key);
    assert!(
        held_whole_page(&source).is_none(),
        "the whole document given up is gone"
    );
    assert!(
        held_page(&source).is_some(),
        "and the hover's page it stood beside is untouched"
    );

    document_cache::forget(&source, OfficeEngine::MicrosoftOffice.as_str());
    let _ = std::fs::remove_file(&source);
}

/// A whole-document refusal mark (`document_cache::refuse` under the `-full` key) answers
/// `whole_refused` only and does not mark the hover page refused (`document_cache::refused`
/// under the plain engine key).
#[test]
fn reads_a_whole_document_refusal_from_its_own_mark() {
    let source = document("whole-refused.doc");
    let whole_key = document_cache::whole_engine(OfficeEngine::MicrosoftOffice.as_str());

    assert!(!whole_refused(&source));
    document_cache::refuse(&source, &whole_key);
    assert!(
        whole_refused(&source),
        "the whole conversion was turned down"
    );
    assert!(
        !document_cache::refused(&source, OfficeEngine::MicrosoftOffice.as_str()),
        "and the hover page is not refused by it"
    );

    document_cache::forget(&source, &whole_key);
    let _ = std::fs::remove_file(&source);
}

/// Write a content-bearing legacy file (`.doc`/`.xls`/`.ppt`) via Office automation so a
/// whole-document export differs from the hover's first page: Word inserts a page break,
/// Excel adds a second sheet (`SecondSheetMarker`), PowerPoint adds two slides.
fn write_legacy_sample(app_kind: OfficeApp, path: &Path) -> Option<()> {
    let app = Object::create(app_kind.prog_id())?;
    let _ = app.set("DisplayAlerts", alerts_off(app_kind));

    let collection = app.member(match app_kind {
        OfficeApp::Word => "Documents",
        OfficeApp::Excel => "Workbooks",
        OfficeApp::PowerPoint => "Presentations",
    })?;
    let document = Object::from_variant(collection.call("Add", &[])?)?;

    match app_kind {
        OfficeApp::Word => {
            if let Some(content) = document.member("Content") {
                let _ = content.call_args("InsertAfter", &[VARIANT::from("First page")]);
                let _ = content.call_args("InsertBreak", &[VARIANT::from(7i32)]); // wdPageBreak
                let _ = content.call_args("InsertAfter", &[VARIANT::from("Second page")]);
            }
        }
        OfficeApp::PowerPoint => {
            if let Some(slides) = document.member("Slides") {
                let _ = slides.call_args("Add", &[VARIANT::from(1i32), VARIANT::from(1i32)]);
                let _ = slides.call_args("Add", &[VARIANT::from(2i32), VARIANT::from(1i32)]);
            }
        }
        OfficeApp::Excel => {
            if let Some(sheet) = document
                .member("Worksheets")
                .and_then(|sheets| sheets.item(1))
            {
                for (cell, value) in [("A1", "Item"), ("B1", "Qty"), ("A2", "Widget"), ("B2", "3")]
                {
                    if let Some(range) = sheet
                        .call_args("Range", &[VARIANT::from(cell)])
                        .and_then(Object::from_variant)
                    {
                        let _ = range.set("Value2", VARIANT::from(value));
                    }
                }
            }
            // Second sheet with a marker so a whole-workbook export can be told from page 1
            // of sheet 1.
            if let Some(second) = document
                .member("Worksheets")
                .and_then(|sheets| sheets.call("Add", &[]))
                .and_then(Object::from_variant)
            {
                if let Some(range) = second
                    .call_args("Range", &[VARIANT::from("A1")])
                    .and_then(Object::from_variant)
                {
                    let _ = range.set("Value2", VARIANT::from("SecondSheetMarker"));
                }
            }
        }
    }

    let saved = match app_kind {
        OfficeApp::Word => document.call(
            "SaveAs2",
            &[
                ("FileName", path_variant(path)),
                ("FileFormat", VARIANT::from(0i32)), // wdFormatDocument (.doc)
            ],
        ),
        OfficeApp::Excel => document.call(
            "SaveAs",
            &[
                ("FileName", path_variant(path)),
                ("FileFormat", VARIANT::from(56i32)), // xlExcel8 (.xls)
            ],
        ),
        OfficeApp::PowerPoint => document.call(
            "SaveAs",
            &[
                ("FileName", path_variant(path)),
                ("Format", VARIANT::from(1i32)), // ppSaveAsPresentation (.ppt)
            ],
        ),
    };

    let _ = document.call("Close", &[("SaveChanges", VARIANT::from(false))]);
    let _ = app.call("Quit", &[]);
    saved.map(|_| ())
}

/// Manual probe (ignored; starts installed Office): for paths from `RHP_OFFICE_WHOLE_PROBE`
/// (split on `;`), or when unset for legacy samples written under
/// `COMMANDCODE_SCRATCHPAD/office-whole-smoke` (or temp), drives `office_render::request_whole`
/// through the worker queue and polls `held_whole_page`/`whole_refused` (45 s timeout),
/// printing `page_engine`, `whole_pdf_is_owed`, `viewer_pdf_for`, landed page and dimensions.
/// Example:
/// ```
/// RHP_OFFICE_WHOLE_PROBE="docs\one.doc;docs\two.ppt" \
///   cargo test -- --ignored --nocapture office_whole_probe
/// ```
#[test]
#[ignore = "starts the installed Office"]
fn office_whole_probe() {
    // Pin and latch the engine choice so `page_engine` below reports Microsoft Office
    // (`src/config/config/engines_in_effect.rs::latch_engines`).
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.office_engine = crate::config::config::OfficeEngine::MicrosoftOffice;
    }
    crate::config::config::latch_engines();

    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }

    let paths: Vec<PathBuf> = match std::env::var("RHP_OFFICE_WHOLE_PROBE") {
        Ok(list) => list
            .split(';')
            .map(str::trim)
            .filter(|path| !path.is_empty())
            .map(PathBuf::from)
            .collect(),
        Err(_) => {
            let folder = std::env::var_os("COMMANDCODE_SCRATCHPAD")
                .map(PathBuf::from)
                .unwrap_or_else(std::env::temp_dir)
                .join("office-whole-smoke");
            std::fs::create_dir_all(&folder).expect("a scratch folder");
            let mut samples = Vec::new();
            for (app_kind, name) in [
                (OfficeApp::Word, "sample.doc"),
                (OfficeApp::Excel, "sample.xls"),
                (OfficeApp::PowerPoint, "sample.ppt"),
            ] {
                let path = folder.join(name);
                let _ = std::fs::remove_file(&path);
                match write_legacy_sample(app_kind, &path) {
                    Some(()) => println!("written: {} ({name})", path.display()),
                    None => {
                        println!(
                            "{name}: not written, skipped ({})",
                            last_failure().unwrap_or_else(|| "no failure recorded".to_string())
                        );
                        continue;
                    }
                }
                samples.push(path);
            }
            samples
        }
    };

    for path in paths {
        println!("\n--- {} ---", path.display());
        println!(
            "exists: {} container: {:?} engine: {:?} whole-supported: {} owned-whole: {}",
            path.exists(),
            container_kind(&path),
            app_for(&path),
            whole_supported(&path),
            held_whole_page(&path).is_some(),
        );
        let engine = crate::formats::office_formats::page_engine(&path);
        println!(
            "page engine: {engine:?}, owed before ask: {}, viewer: {:?}",
            crate::engines::pdf_viewer::whole_pdf_is_owed(&path, true),
            crate::engines::pdf_viewer::viewer_pdf_for(&path),
        );

        let started = Instant::now();
        crate::engines::office_render::request_whole(&path);
        let landed = loop {
            if held_whole_page(&path).is_some() {
                break true;
            }
            if whole_refused(&path) {
                break false;
            }
            if started.elapsed() > Duration::from_secs(45) {
                println!("timed out after {:?}", started.elapsed());
                break false;
            }
            std::thread::sleep(Duration::from_millis(50));
        };

        println!(
            "whole landed: {} in {:?}, last failure: {}",
            landed,
            started.elapsed(),
            last_failure().unwrap_or_else(|| "none recorded".to_string())
        );
        if let Some(page) = held_whole_page(&path) {
            println!(
                "whole page: {:?} ({} bytes)",
                page.kind,
                std::fs::metadata(&page.path)
                    .map(|metadata| metadata.len())
                    .unwrap_or(0)
            );
            let drawing = path.clone();
            let dimensions = std::thread::spawn(move || {
                crate::readers::pdf_preview::initialize_apartment();
                crate::readers::office_preview::whole_page_for(
                    &drawing,
                    crate::config::config::OfficeEngine::MicrosoftOffice,
                )
                .and_then(|page| crate::readers::pdf_preview::page_dimensions(&page))
            })
            .join()
            .ok()
            .flatten();
            println!("whole dimensions: {dimensions:?}");
        }
        println!(
            "owed after ask: {}, viewer: {:?}",
            crate::engines::pdf_viewer::whole_pdf_is_owed(&path, true),
            crate::engines::pdf_viewer::viewer_pdf_for(&path),
        );
    }

    crate::engines::office_render::stop_engines();
}

/// Manual probe (ignored; starts installed Office): writes a sample and a copy per family,
/// renders a cold pass (one family after another) and a warm pass (each copy) through
/// `render_here` with one `Engines` holder, printing rendered/time/engine count, and asserts
/// every rendered family's engine is still held at the end.
///
/// WHY: `Engines` keeps one engine slot per family
/// (`src/engines/office_render/engines.rs::Engines`) so crossing Word/Excel/PowerPoint does
/// not quit and restart an application each time.
/// `cargo test -- --ignored --nocapture office_engines_side_by_side`
#[test]
#[ignore = "starts the installed Office and writes sample documents"]
fn office_engines_side_by_side() {
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }

    let folder = std::env::var_os("COMMANDCODE_SCRATCHPAD")
        .map(PathBuf::from)
        .unwrap_or_else(std::env::temp_dir)
        .join("office-engines");
    std::fs::create_dir_all(&folder).expect("a scratch folder");

    // A sample per family and a copy under another path: the cache key hashes the path
    // (`src/engines/document_cache.rs::key`), so the warm pass really renders.
    let mut samples: Vec<(&str, OfficeApp, PathBuf, PathBuf)> = Vec::new();
    for (app_kind, name) in [
        (OfficeApp::Word, "sample.docx"),
        (OfficeApp::Excel, "sample.xlsx"),
        (OfficeApp::PowerPoint, "sample.pptx"),
    ] {
        let path = folder.join(name);
        let again = folder.join(format!("again-{name}"));
        let _ = std::fs::remove_file(&path);
        let _ = std::fs::remove_file(&again);

        if write_sample(app_kind, &path).is_none() {
            println!("{name}: not written, skipped");
            continue;
        }
        let _ = std::fs::copy(&path, &again);
        samples.push((name, app_kind, path, again));
    }

    // One `Engines` holder across families, as the worker keeps.
    let mut engines = Engines::new();

    let render_one = |engines: &mut Engines, path: &Path| {
        let request = RenderRequest {
            source: path.to_path_buf(),
            width: 1280,
            height: 800,
            generation: 1,
            requested: Instant::now(),
        };
        let started = Instant::now();
        let outcome = render_here(engines, &request);
        (outcome, started.elapsed())
    };

    println!("\n--- cold, one family after another ---");
    for (name, _, path, _) in &samples {
        let (outcome, took) = render_one(&mut engines, path);
        println!(
            "{name}: rendered {} in {took:?}, engines held {}",
            outcome == RenderOutcome::Rendered,
            engines.iter().count()
        );
    }

    println!("\n--- warm, a second document of each family ---");
    for (name, _, _, again) in &samples {
        let (outcome, took) = render_one(&mut engines, again);
        println!(
            "{name}: rendered {} in {took:?}, engines held {}",
            outcome == RenderOutcome::Rendered,
            engines.iter().count()
        );
    }

    // INVARIANT: every rendered family's engine is still held after all three were asked.
    for (name, app_kind, _, _) in &samples {
        assert!(
            engines.get(*app_kind).is_some(),
            "{name} left no engine behind"
        );
    }

    engines.drop_all();
}

/// Manual probe (ignored; starts installed Office): renders paths from `RHP_WARM_PROBE`
/// (split on `;`) one after another through `render_here` reusing the kept family engines
/// in one `Engines`, printing rendered/page kind/owned pids before->after/last failure.
/// Every path must be distinct: the cache key hashes the path, so a repeated path answers
/// from cache without reaching the engine (pass the same workbook under two names).
/// `cargo test -- --ignored --nocapture excel_warm_render_probe`
#[test]
#[ignore = "starts the installed Office"]
fn excel_warm_render_probe() {
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }

    let Ok(list) = std::env::var("RHP_WARM_PROBE") else {
        println!("set RHP_WARM_PROBE to one or more paths, separated by ';'");
        return;
    };
    let paths: Vec<PathBuf> = list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
        .map(PathBuf::from)
        .collect();

    let mut engines = Engines::new();
    for path in &paths {
        let request = RenderRequest {
            source: path.clone(),
            width: 1280,
            height: 800,
            generation: 1,
            requested: Instant::now(),
        };

        let engine_before = app_for(path)
            .and_then(|app_kind| engines.get(app_kind))
            .map(|engine| engine.owned_pids.clone());
        let started = Instant::now();
        let outcome = render_here(&mut engines, &request);
        let took = started.elapsed();
        let kind = held_page(path).map(|page| page.kind);
        let engine_after = app_for(path)
            .and_then(|app_kind| engines.get(app_kind))
            .map(|engine| engine.owned_pids.clone());

        println!(
            "{}: rendered {} in {took:?}, page {:?}, engine {:?} -> {:?}, last failure: {}",
            path.file_name().unwrap_or_default().to_string_lossy(),
            outcome == RenderOutcome::Rendered,
            kind,
            engine_before,
            engine_after,
            last_failure().unwrap_or_else(|| "none".to_string())
        );
    }

    engines.drop_all();
}

/// Excel `xlCalculationManual` constant (-4135): keeps manual calculation on.
const XL_CALCULATION_MANUAL: i32 = -4135;

/// Manual probe (ignored; starts installed Excel): measures whether opening a stale workbook
/// recalculates. With `Calculation = xlCalculationManual` and `CalculateBeforeSave = false`:
/// A1=1, B1=`=A1+1` (B1=2), then A1=5 (B1 stays 2), SaveAs; reopens with manual vs default
/// setting via `read_saved` and prints B1. Prints only: 6 = recalculated on open, 2 = stale
/// value preserved. A volatile formula would say nothing (recalculates on open in any mode).
/// `cargo test -- --ignored --nocapture excel_calculation_probe`
#[test]
#[ignore = "starts the installed Excel and writes a workbook"]
fn excel_calculation_probe() {
    unsafe {
        let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
    }

    let folder = std::env::var_os("COMMANDCODE_SCRATCHPAD")
        .map(PathBuf::from)
        .unwrap_or_else(std::env::temp_dir)
        .join("office-calculation");
    std::fs::create_dir_all(&folder).expect("a scratch folder");
    let path = folder.join("stale.xlsx");
    let _ = std::fs::remove_file(&path);

    {
        let Some(app) = Object::create(OfficeApp::Excel.prog_id()) else {
            println!("no Excel");
            return;
        };
        let _ = app.set("DisplayAlerts", alerts_off(OfficeApp::Excel));
        with_a_workbook(&app, || {
            let _ = app.set("Calculation", VARIANT::from(XL_CALCULATION_MANUAL));
            // `CalculateBeforeSave = false`: otherwise SaveAs recalculates and the file
            // holds the worked-out value (6) instead of the stale one (2).
            let _ = app.set("CalculateBeforeSave", VARIANT::from(false));
        });

        let Some(book) = app
            .member("Workbooks")
            .and_then(|books| books.call("Add", &[]))
            .and_then(Object::from_variant)
        else {
            println!("no workbook");
            return;
        };
        let Some(sheet) = book.member("Worksheets").and_then(|sheets| sheets.item(1)) else {
            println!("no worksheet");
            return;
        };

        set_cell(&sheet, "A1", VARIANT::from(1i32));
        set_cell(&sheet, "B1", VARIANT::from("=A1+1"));
        println!("B1 once entered:        {:?}", read_cell(&sheet, "B1"));

        // The A1 change manual calculation is meant to hide (B1 should stay 2).
        set_cell(&sheet, "A1", VARIANT::from(5i32));
        println!("B1 after A1 became 5:   {:?}", read_cell(&sheet, "B1"));

        let _ = book.call("SaveAs", &[("Filename", path_variant(&path))]);
        println!("B1 as it was saved:     {:?}", read_cell(&sheet, "B1"));

        let _ = book.call("Close", &[("SaveChanges", VARIANT::from(false))]);
        let _ = app.call("Quit", &[]);
    }

    println!(
        "opened with calculation manual:  B1 = {:?}",
        read_saved(&path, "B1", true)
    );
    println!(
        "opened with Excel's own setting: B1 = {:?}",
        read_saved(&path, "B1", false)
    );
    println!("(a recalculation is the 6; the saved value is the 2)");
}

/// Read one worksheet cell's `Value2` as a string, by address (`A1`).
fn read_cell(sheet: &Object, address: &str) -> Option<String> {
    sheet
        .call_args("Range", &[VARIANT::from(address)])
        .and_then(Object::from_variant)
        .and_then(|cell| cell.value("Value2"))
        .map(|value| value.to_string())
}

fn set_cell(sheet: &Object, address: &str, value: VARIANT) {
    if let Some(cell) = sheet
        .call_args("Range", &[VARIANT::from(address)])
        .and_then(Object::from_variant)
    {
        let _ = cell.set("Value2", value);
    }
}

/// Read one cell of `path` on disk in a fresh Excel instance (`ReadOnly`) and close. When
/// `manual` is true, sets `Calculation = XL_CALCULATION_MANUAL` first through the test-only
/// `with_a_workbook`; that helper opens a scratch workbook because Excel refuses
/// `Application.Calculation` with no workbook open.
fn read_saved(path: &Path, address: &str, manual: bool) -> Option<String> {
    let app = Object::create(OfficeApp::Excel.prog_id())?;
    let _ = app.set("DisplayAlerts", alerts_off(OfficeApp::Excel));

    if manual {
        // Excel refuses `Application.Calculation` with no workbook open; `with_a_workbook`
        // (test-only; the engine no longer sets manual calculation) opens/closes a scratch
        // workbook just for this set.
        with_a_workbook(&app, || {
            let _ = app.set("Calculation", VARIANT::from(XL_CALCULATION_MANUAL));
        });
    }

    let book = app
        .member("Workbooks")
        .and_then(|books| {
            books.call(
                "Open",
                &[
                    ("FileName", path_variant(path)),
                    ("ReadOnly", VARIANT::from(true)),
                ],
            )
        })
        .and_then(Object::from_variant)?;

    let value = book
        .member("Worksheets")
        .and_then(|sheets| sheets.item(1))
        .and_then(|sheet| read_cell(&sheet, address));

    let _ = book.call("Close", &[("SaveChanges", VARIANT::from(false))]);
    let _ = app.call("Quit", &[]);
    value
}

/// `the_engine_is_idle(idle, idle_for)` = `afk::engine_is_idle(idle, idle_for)` &&
/// !(idle == Away && `a_local_preview_shows_family(app_kind)`). With `afk_timer_seconds = 60`
/// and activity backdated 60 s (run away), a local hover showing `report.docx` spares Word
/// under `Away`; Excel and PowerPoint are idle; clearing the hover makes Word idle too;
/// `Seconds(0)` is idle and `Indefinite` never.
#[test]
fn the_away_timer_spares_the_office_family_a_local_hover_is_showing() {
    use crate::app::afk;
    use crate::app::seam;
    use crate::config::config::EngineIdle;
    use crate::ui::preview_window;

    let _room = preview_window::tests::the_room_to_itself();
    let timer = crate::CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    preview_window::tests::stand_the_local_pin_showing(None);
    preview_window::note_the_shown_hover(Some(Path::new("report.docx")));
    afk::note_activity_at_tick_ms(seam::tick_millis().saturating_sub(60_000));

    assert!(
        !the_engine_is_idle(EngineIdle::Away, OfficeApp::Word, Duration::ZERO),
        "the family the hover is showing is spared under Away"
    );
    assert!(
        the_engine_is_idle(EngineIdle::Away, OfficeApp::Excel, Duration::ZERO),
        "an unused sibling family is still let go"
    );
    assert!(
        the_engine_is_idle(EngineIdle::Away, OfficeApp::PowerPoint, Duration::ZERO),
        "and so is every other sibling"
    );

    preview_window::note_the_shown_hover(None);
    assert!(
        the_engine_is_idle(EngineIdle::Away, OfficeApp::Word, Duration::ZERO),
        "and the family goes once the hover has gone"
    );

    assert!(the_engine_is_idle(
        EngineIdle::Seconds(0),
        OfficeApp::Word,
        Duration::ZERO
    ));
    assert!(!the_engine_is_idle(
        EngineIdle::Indefinite,
        OfficeApp::Word,
        Duration::from_secs(365 * 24 * 60 * 60)
    ));

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    afk::reset_activity_for_test();
}

/// Same `the_engine_is_idle` rule as the hover test with a local pin showing `book.xlsx`:
/// Excel is spared under `Away` while Word is idle, and Excel is idle once the pin closes.
#[test]
fn the_away_timer_spares_the_office_family_a_local_pin_is_showing() {
    use crate::app::afk;
    use crate::app::seam;
    use crate::config::config::EngineIdle;
    use crate::ui::preview_window;

    let _room = preview_window::tests::the_room_to_itself();
    let timer = crate::CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    preview_window::note_the_shown_hover(None);
    preview_window::tests::stand_the_local_pin_showing(Some(Path::new("book.xlsx")));
    afk::note_activity_at_tick_ms(seam::tick_millis().saturating_sub(60_000));

    assert!(
        !the_engine_is_idle(EngineIdle::Away, OfficeApp::Excel, Duration::ZERO),
        "the family the pin is showing is spared under Away"
    );
    assert!(
        the_engine_is_idle(EngineIdle::Away, OfficeApp::Word, Duration::ZERO),
        "an unused sibling family is still let go"
    );

    preview_window::tests::stand_the_local_pin_showing(None);
    assert!(
        the_engine_is_idle(EngineIdle::Away, OfficeApp::Excel, Duration::ZERO),
        "and the family goes once the pin has closed"
    );

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    afk::reset_activity_for_test();
}

/// Under `Away` with the user present (`afk::note_activity()`): `engine_is_idle(Away, t)` is
/// `t >= afk_timer_seconds` (60 s), so hovering unrelated files cannot keep an engine warm
/// forever. A local hover on `report.docx` still spares Word; `Seconds(30)` expires at >= 30 s
/// and not at 29 s; `Indefinite` never expires.
#[test]
fn the_away_timer_caps_an_office_engine_while_the_user_is_present() {
    use crate::app::afk;
    use crate::config::config::EngineIdle;
    use crate::ui::preview_window;

    let _room = preview_window::tests::the_room_to_itself();
    let timer = crate::CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = crate::CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    preview_window::tests::stand_the_local_pin_showing(None);
    preview_window::note_the_shown_hover(None);
    afk::note_activity();

    assert!(
        !the_engine_is_idle(EngineIdle::Away, OfficeApp::Word, Duration::from_secs(59)),
        "an engine inside the cap is kept while the user is present"
    );
    assert!(
        the_engine_is_idle(EngineIdle::Away, OfficeApp::Word, Duration::from_secs(60)),
        "an engine idle for the away timer is let go while the user is present"
    );

    preview_window::note_the_shown_hover(Some(Path::new("report.docx")));
    assert!(
        !the_engine_is_idle(EngineIdle::Away, OfficeApp::Word, Duration::from_secs(60)),
        "and the local preview of its family still spares it"
    );
    preview_window::note_the_shown_hover(None);
    assert!(the_engine_is_idle(
        EngineIdle::Away,
        OfficeApp::Word,
        Duration::from_secs(60)
    ));

    assert!(the_engine_is_idle(
        EngineIdle::Seconds(30),
        OfficeApp::Word,
        Duration::from_secs(30)
    ));
    assert!(!the_engine_is_idle(
        EngineIdle::Seconds(30),
        OfficeApp::Word,
        Duration::from_secs(29)
    ));
    assert!(!the_engine_is_idle(
        EngineIdle::Indefinite,
        OfficeApp::Word,
        Duration::from_secs(365 * 24 * 60 * 60)
    ));

    if let Ok(mut config) = crate::CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    afk::reset_activity_for_test();
}
