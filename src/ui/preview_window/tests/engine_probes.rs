use super::*;

/// Manual probe for the hover path of a document already on disk: measure (`media_dimensions`),
/// place (`compute_mouse_layout`) and load (`load_media`), printing engine choice, scale, measure,
/// layout and load result. Ignored; reads `;`-separated paths from `RHP_OFFICE_PROBE`, e.g.
/// `$env:RHP_OFFICE_PROBE = "<project-root>\docs\one.xlsx"; cargo test -- --ignored --nocapture office_hover_probe`.
#[test]
#[ignore = "reads the files named in RHP_OFFICE_PROBE"]
fn office_hover_probe() {
    let _room = the_room_to_itself();

    // ORDER: preview loader threads enter an MTA before their first WinRT call
    // (`src/ui/preview_window/load_dispatch.rs::spawn_load_worker`,
    // `src/ui/preview_window/event_loop.rs::run_preview_window`); this test thread must do the same
    // before `Windows.Data.Pdf` reads a page (`src/readers/pdf_preview.rs::initialize_apartment`).
    pdf_preview::initialize_apartment();

    let Ok(list) = std::env::var("RHP_OFFICE_PROBE") else {
        println!("set RHP_OFFICE_PROBE to one or more paths, separated by ';'");
        return;
    };

    // 1920x1080 at 96 DPI with a cursor inside: the display and pointer a hover arrives with.
    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let (cursor_x, cursor_y) = (900, 500);
    let dpi = 96;

    for path in list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
    {
        let path = PathBuf::from(path);
        println!("\n--- {} ---", path.display());

        // Routing: `office_render_is_due` (800 = render-room width a held page is checked against),
        // `office_formats::page_engine` (chosen engine), `libre_formats::engine_page_kind`
        // (render-engine page kind) and `office_formats::app_installed` (owning Office app
        // registered). A render-engine page is measured at the document's own size once drawn; a
        // hover laid out as a wait for one uses `office_preview::WAITING_BOX` (36 px spinner box).
        println!(
            "engines: office tier = {}, chosen engine = {:?}, render engine = {:?}, \
                 application installed = {}",
            office_render_is_due(&path, 800),
            office_formats::page_engine(&path),
            libre_formats::engine_page_kind(&path),
            office_formats::app_installed(&path),
        );
        println!(
            "render engine page: {}, refused = {}",
            libreoffice_render::rendered_page(&path)
                .map(|page| page.display().to_string())
                .unwrap_or_else(|| "none".to_string()),
            libreoffice_render::refused(&path)
        );

        let configured = current_hover_scales().picture;
        let scale = effective_preview_scale(&path, current_hover_scales());
        println!("scale: configured {configured:?}, effective {scale:?}");

        let Some(dimensions) = media_dimensions(&path, bounds, dpi, TEST_SCREEN_HEIGHT) else {
            println!("measure: nothing — the hover shows no preview");
            continue;
        };
        println!("measure: {dimensions:?}");

        let Some(layout) = compute_mouse_layout(
            cursor_x,
            cursor_y,
            HoverPlacement {
                orig_dims: dimensions,
                avoid: None,
                follow_cursor: false,
                bypass_placement: false,
                preview_scale: scale,
                at_the_pointer_corner: false,
            },
            bounds,
            dpi,
        ) else {
            println!("layout: none — the hover shows no preview");
            continue;
        };
        println!(
            "layout: {}x{} at ({}, {}), free room {}x{}",
            layout.preview_w,
            layout.preview_h,
            layout.pos_x,
            layout.pos_y,
            layout.max_width,
            layout.max_height
        );

        let cancel = Arc::new(AtomicBool::new(false));
        let started = Instant::now();
        match load_media(
            &path,
            layout.max_width,
            layout.max_height,
            scale,
            dpi,
            TEST_SCREEN_HEIGHT,
            // Probe load: `None` text scale (configuration's `Font Size`,
            // `text_font_scale_percent`, no reader override), `resume_at = 0` (first frame),
            // `remember = true` (cache as a hover does; see `load_media`).
            None,
            Arc::clone(&cancel),
            0,
            true,
        ) {
            Some(media) => println!(
                "loaded: {}x{}, {} frame(s), in {:?}",
                media.current_width(),
                media.current_height(),
                media.frames.len(),
                started.elapsed()
            ),
            None => println!(
                "loaded: nothing — the hover blinks, in {:?}",
                started.elapsed()
            ),
        }
    }
}

/// Manual probe for the hover path of a document an installed external render engine draws: the
/// render-engine path with a wait in the middle - measure as the wait for a page, request it
/// (`request_libre_render`), watch for it (250 ms poll, 90 s cap), then measure and load from the
/// page. Prints each list's name claim (`src/ui/preview_window/engine_render.rs::named_as`),
/// `libre_render_is_due`, `src/engines/libreoffice_render.rs::available` and the request's answer.
/// Ignored; reads `;`-separated paths
/// from `RHP_LIBRE_PROBE`, e.g.
/// `$env:RHP_LIBRE_PROBE = "<project-root>\art\logo.cdr"; cargo test -- --ignored --nocapture libre_hover_probe`.
#[test]
#[ignore = "reads the files named in RHP_LIBRE_PROBE and starts the installed LibreOffice"]
fn libre_hover_probe() {
    let _room = the_room_to_itself();

    pdf_preview::initialize_apartment();

    let Ok(list) = std::env::var("RHP_LIBRE_PROBE") else {
        println!("set RHP_LIBRE_PROBE to one or more paths, separated by ';'");
        return;
    };

    // `RHP_LIBRE_PROBE_FORCE`: comma-separated extensions forced into `CONFIG.libre_extensions`
    // in memory only (config file not written), normalized like `[libre] extensions` (lowercase,
    // leading dot trimmed). Lets a name the app would not hand the engine reach
    // `libre_render_is_due` so the give-up (`libreoffice_render::refused`) can be watched on files
    // no engine filter draws.
    if let Ok(forced) = std::env::var("RHP_LIBRE_PROBE_FORCE") {
        if let Ok(mut config) = crate::CONFIG.lock() {
            for name in forced
                .split(',')
                .map(str::trim)
                .filter(|name| !name.is_empty())
            {
                let name = name.trim_start_matches('.').to_lowercase();
                if !config.libre_extensions.contains(&name) {
                    config.libre_extensions.push(name.clone());
                }
                println!("forced `{name}` into [libre] for this run");
            }
        }
    }

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let dpi = 96;
    let (cursor_x, cursor_y) = (900, 500);

    for path in list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
    {
        let path = PathBuf::from(path);
        println!("\n--- {} ---", path.display());
        println!("engine available: {}", libreoffice_render::available());
        let text_lists = {
            let config = crate::CONFIG.lock().expect("the configuration");
            crate::formats::routing::named_as(&path, &config, PreviewType::Text)
        };
        println!(
            "kinds: video = {}, pdf = {}, office = {}, libre = {}, design = {}, vector = {}, text = {}",
            named_as(&path, PreviewType::Videos),
            pdf_preview::is_pdf_file(&path),
            named_as(&path, PreviewType::Document),
            named_as(&path, PreviewType::Libre),
            named_as(&path, PreviewType::Design),
            named_as(&path, PreviewType::Vector),
            text_lists,
        );

        let scale = effective_preview_scale(&path, current_hover_scales());
        println!("scale: {scale:?}");
        println!("render due: {}", libre_render_is_due(&path));
        println!(
            "measure before the page: {:?} — the spinner's own box is {}",
            media_dimensions(&path, bounds, dpi, TEST_SCREEN_HEIGHT),
            office_preview::WAITING_BOX
        );

        // Ask the engine for this hover's page as the loop would; `0` = probe generation tag.
        // `None` unless `libre_render_is_due`: no external engine owns the file (another list
        // claims it, the Office automation tier owns it, or none is installed), kind disabled,
        // page already drawn, or refused.
        let Some(_waiting) = request_libre_render(&path, 0) else {
            println!("request: nothing — the engine is not asked about this file");
            continue;
        };

        // ORDER: poll every 250 ms until a page lands, the engine refuses, or the 90 s cap.
        let started = Instant::now();
        let mut page = None;
        while page.is_none()
            && !libreoffice_render::refused(&path)
            && started.elapsed() < Duration::from_secs(90)
        {
            std::thread::sleep(Duration::from_millis(250));
            page = libreoffice_render::rendered_page(&path);
        }
        println!(
            "engine: page = {}, refused = {}, after {:?}",
            page.as_ref()
                .map(|page| page.display().to_string())
                .unwrap_or_else(|| "none".to_string()),
            libreoffice_render::refused(&path),
            started.elapsed()
        );

        if page.is_none() {
            continue;
        }

        // Replay, as the loop does when the page lands: measure again from the page, place, load.
        let Some(dimensions) = media_dimensions(&path, bounds, dpi, TEST_SCREEN_HEIGHT) else {
            println!("measure after the page: nothing — the hover shows no preview");
            continue;
        };
        println!("measure after the page: {dimensions:?}");

        let Some(layout) = compute_mouse_layout(
            cursor_x,
            cursor_y,
            HoverPlacement {
                orig_dims: dimensions,
                avoid: None,
                follow_cursor: false,
                bypass_placement: false,
                preview_scale: scale,
                at_the_pointer_corner: false,
            },
            bounds,
            dpi,
        ) else {
            println!("layout: none — the hover shows no preview");
            continue;
        };

        let cancel = Arc::new(AtomicBool::new(false));
        let started = Instant::now();
        match load_media(
            &path,
            layout.max_width,
            layout.max_height,
            scale,
            dpi,
            TEST_SCREEN_HEIGHT,
            // Probe load: `None` text scale (configuration's `Font Size`,
            // `text_font_scale_percent`, no reader override), `resume_at = 0` (first frame),
            // `remember = true` (cache as a hover does; see `load_media`).
            None,
            Arc::clone(&cancel),
            0,
            true,
        ) {
            Some(media) => println!(
                "loaded: {}x{}, {} frame(s), in {:?}",
                media.current_width(),
                media.current_height(),
                media.frames.len(),
                started.elapsed()
            ),
            None => println!(
                "loaded: nothing — the hover blinks, in {:?}",
                started.elapsed()
            ),
        }
    }
}

/// Manual probe for the hover path of an archive an installed PeaZip lists: an engine path with a
/// wait in the middle - measure as the wait for a listing, request it (`request_peazip_render`),
/// poll `crate::readers::archive_listing::listing_for` for the engine-stored listing (250 ms,
/// 90 s cap), then measure and load from it. Ignored; reads `;`-separated paths from
/// `RHP_PEAZIP_PROBE`, e.g.
/// `$env:RHP_PEAZIP_PROBE = "<project-root>\downloads\backup.cab"; cargo test -- --ignored --nocapture peazip_hover_probe`.
///
/// Prints routing: `crate::formats::lists::PEAZIP.claims` (name list),
/// `peazip_formats::is_engine_archive` (bytes first, then name), `peazip_render::available`
/// (SevenZip console archiver only, NOT the per-path `available_for` that `peazip_render_is_due`
/// gates on), `refused`/`listed` state and `peazip_render_is_due`. That last predicate is the
/// loader's too: `spawn_load_worker` sets `LoadResult::awaiting_render` from it, and a missed load
/// with `awaiting_render == false` drops the hover instead of waiting.
/// XREF: `src/ui/preview_window/engine_render.rs::peazip_render_is_due`,
/// `src/ui/preview_window/load_dispatch.rs::spawn_load_worker`.
#[test]
#[ignore = "reads the files named in RHP_PEAZIP_PROBE and starts the installed PeaZip"]
fn peazip_hover_probe() {
    let _room = the_room_to_itself();

    let Ok(list) = std::env::var("RHP_PEAZIP_PROBE") else {
        println!("set RHP_PEAZIP_PROBE to one or more paths, separated by ';'");
        return;
    };

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let dpi = 96;
    let (cursor_x, cursor_y) = (900, 500);

    for path in list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
    {
        let path = PathBuf::from(path);
        println!("\n--- {} ---", path.display());

        let claimed = crate::CONFIG
            .lock()
            .map(|config| crate::formats::lists::PEAZIP.claims(&path, &config))
            .unwrap_or(false);

        println!(
            "kinds: peazip list = {claimed}, engine archive = {}, engine available = {}",
            peazip_formats::is_engine_archive(&path),
            peazip_render::available()
        );
        println!(
            "state: refused = {}, listed = {}, render due = {}",
            peazip_render::refused(&path),
            peazip_render::listed(&path),
            peazip_render_is_due(&path)
        );

        let scale = effective_preview_scale(&path, current_hover_scales());
        println!("scale: {scale:?}");
        println!(
            "measure before the listing: {:?} — the spinner's own box is {}",
            media_dimensions(&path, bounds, dpi, TEST_SCREEN_HEIGHT),
            office_preview::WAITING_BOX
        );

        // Ask the engine for this hover's listing as the loop would; `0` = probe generation tag.
        // `None` unless `peazip_render_is_due`: `is_engine_archive`, Peazip enabled, per-path
        // `available_for`, not refused, not already listed.
        let Some(_waiting) = request_peazip_render(&path, 0) else {
            println!("request: nothing — the engine is not asked about this file");
            continue;
        };

        // ORDER: poll every 250 ms until a listing lands, the engine refuses, or the 90 s cap.
        let started = Instant::now();
        let mut listing = None;
        while listing.is_none()
            && !peazip_render::refused(&path)
            && started.elapsed() < Duration::from_secs(90)
        {
            std::thread::sleep(Duration::from_millis(250));
            listing = crate::readers::archive_listing::listing_for(&path, None);
        }

        println!(
            "engine: listed = {}, refused = {}, after {:?}",
            listing.is_some(),
            peazip_render::refused(&path),
            started.elapsed()
        );

        if let Some(listing) = &listing {
            println!(
                "listing: {} entries, {} bytes over them, packed {:?}, file {}",
                listing.entries.len(),
                listing.total_size,
                listing.packed_total,
                listing.file_size
            );
            for entry in listing.entries.iter().take(4) {
                println!(
                    "  {} ({} bytes, packed {:?}, dir {})",
                    entry.name, entry.size, entry.packed, entry.is_dir
                );
            }
        }

        // Replay, as the loop does when the listing lands: measure again from the listing, place,
        // load.
        let Some(dimensions) = media_dimensions(&path, bounds, dpi, TEST_SCREEN_HEIGHT) else {
            println!("measure after the listing: nothing — the hover shows no preview");
            continue;
        };
        println!("measure after the listing: {dimensions:?}");

        let Some(layout) = compute_mouse_layout(
            cursor_x,
            cursor_y,
            HoverPlacement {
                orig_dims: dimensions,
                avoid: None,
                follow_cursor: false,
                bypass_placement: false,
                preview_scale: scale,
                at_the_pointer_corner: false,
            },
            bounds,
            dpi,
        ) else {
            println!("layout: none — the hover shows no preview");
            continue;
        };
        println!(
            "layout: {}x{} at ({}, {}), free room {}x{}",
            layout.preview_w,
            layout.preview_h,
            layout.pos_x,
            layout.pos_y,
            layout.max_width,
            layout.max_height
        );

        let cancel = Arc::new(AtomicBool::new(false));
        let started = Instant::now();
        match load_media(
            &path,
            layout.max_width,
            layout.max_height,
            scale,
            dpi,
            TEST_SCREEN_HEIGHT,
            // Probe load: `None` text scale (configuration's `Font Size`,
            // `text_font_scale_percent`, no reader override), `resume_at = 0` (first frame),
            // `remember = true` (cache as a hover does; see `load_media`).
            None,
            Arc::clone(&cancel),
            0,
            true,
        ) {
            Some(media) => println!(
                "loaded: {}x{}, {} frame(s), in {:?}",
                media.current_width(),
                media.current_height(),
                media.frames.len(),
                started.elapsed()
            ),
            None => println!(
                "loaded: nothing — the hover blinks, in {:?}",
                started.elapsed()
            ),
        }
    }
}

/// Manual probe for the hover path of a comic container (the `Ebook` kind's non-engine half):
/// prints the `[ebook]` routing block, the first plate `comic_preview::first_page_name` picks,
/// its header size (`comic_preview::dimensions`), scale, layout and load timings. No engine wait:
/// the container is read in-process (listing plus one plate). Ignored; reads `;`-separated paths
/// from `RHP_COMIC_PROBE`, e.g.
/// `$env:RHP_COMIC_PROBE = "<project-root>\manga\vol1.cbz;<project-root>\manga\vol2.cbr"; cargo test -- --ignored --nocapture comic_hover_probe`.
#[test]
#[ignore = "reads the files named in RHP_COMIC_PROBE"]
fn comic_hover_probe() {
    let _room = the_room_to_itself();

    let Ok(list) = std::env::var("RHP_COMIC_PROBE") else {
        println!("set RHP_COMIC_PROBE to one or more paths, separated by ';'");
        return;
    };

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let dpi = 96;
    let (cursor_x, cursor_y) = (900, 500);

    for path in list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
        .map(PathBuf::from)
    {
        println!("\n--- {} ---", path.display());

        // `claimed` is list membership (`EBOOK.claims`); `page_name` is the PDF page spelling
        // (`src/formats/ebook_formats.rs::page_spelling`: `pdf`/`pdfa`/`epdf`), not a second
        // `EBOOK.claims` call. `comic name` (`claimed && !page_name`) is then true only for an
        // `[ebook]` name the list claims that is not one of the three page spellings (`cbc`,
        // `cbr`, `cbz` among them), so the probe separates a PDF page spelling from a comic.
        let (claimed, page_name) = crate::CONFIG
            .lock()
            .map(|config| {
                (
                    crate::formats::lists::EBOOK.claims(&path, &config),
                    crate::formats::ebook_formats::page_spelling(&path),
                )
            })
            .unwrap_or((false, false));

        println!(
            "kinds: ebook list = {claimed}, page name = {page_name}, comic name = {}, preview = {}",
            claimed && !page_name,
            previewed_as(&path, PreviewType::Ebook)
        );

        let started = Instant::now();
        let Some(plate) = comic_preview::first_page_name(&path) else {
            println!(
                "plate: none — the container holds no page this app can draw, after {:?}",
                started.elapsed()
            );
            continue;
        };
        println!("plate: `{plate}` chosen in {:?}", started.elapsed());

        let started = Instant::now();
        let dimensions = comic_preview::dimensions(&path);
        println!("size: {dimensions:?} read in {:?}", started.elapsed());

        let scale = effective_preview_scale(&path, current_hover_scales());
        println!("scale: {scale:?}");

        let Some(measured) = media_dimensions(&path, bounds, dpi, TEST_SCREEN_HEIGHT) else {
            println!("measure: nothing — the hover shows no preview");
            continue;
        };
        println!("measure: {measured:?}");

        let Some(layout) = compute_mouse_layout(
            cursor_x,
            cursor_y,
            HoverPlacement {
                orig_dims: measured,
                avoid: None,
                follow_cursor: false,
                bypass_placement: false,
                preview_scale: scale,
                at_the_pointer_corner: false,
            },
            bounds,
            dpi,
        ) else {
            println!("layout: none — the hover shows no preview");
            continue;
        };
        println!(
            "layout: {}x{} at ({}, {}), free room {}x{}",
            layout.preview_w,
            layout.preview_h,
            layout.pos_x,
            layout.pos_y,
            layout.max_width,
            layout.max_height
        );

        let cancel = Arc::new(AtomicBool::new(false));
        let started = Instant::now();
        match load_media(
            &path,
            layout.max_width,
            layout.max_height,
            scale,
            dpi,
            TEST_SCREEN_HEIGHT,
            // Probe load: `None` text scale (configuration's `Font Size`,
            // `text_font_scale_percent`, no reader override), `resume_at = 0` (first frame),
            // `remember = true` (cache as a hover does; see `load_media`).
            None,
            Arc::clone(&cancel),
            0,
            true,
        ) {
            Some(media) => println!(
                "loaded: {}x{}, {} frame(s), in {:?}",
                media.current_width(),
                media.current_height(),
                media.frames.len(),
                started.elapsed()
            ),
            None => println!(
                "loaded: nothing — the hover blinks, in {:?}",
                started.elapsed()
            ),
        }
    }
}

/// Manual probe for the hover path of a book an installed Calibre converts: the render-engine path
/// with a slower engine behind it - measure as the wait for a page, request conversion
/// (`request_calibre_render`), poll `calibre_render::rendered_page` (250 ms, 300 s cap), then
/// measure and load from the resulting page (`pdf_preview::{page_dimensions, book_page}`).
/// Ignored; reads `;`-separated paths from `RHP_CALIBRE_PROBE`, e.g.
/// `$env:RHP_CALIBRE_PROBE = "<project-root>\books\book.mobi;<project-root>\books\book.epub"; cargo test -- --ignored --nocapture calibre_hover_probe`.
///
/// Prints routing: `crate::formats::lists::CALIBRE.claims` (name list),
/// `calibre_formats::is_engine_ebook` (bytes first, then name), `calibre_render::available`,
/// `refused`/`rendered_page` state and `calibre_render_is_due` (the loader's own predicate:
/// `spawn_load_worker` sets `LoadResult::awaiting_render` from it, and a missed load not flagged
/// awaiting drops the hover).
/// XREF: `src/ui/preview_window/engine_render.rs::calibre_render_is_due`,
/// `src/ui/preview_window/load_dispatch.rs::spawn_load_worker`.
#[test]
#[ignore = "reads the files named in RHP_CALIBRE_PROBE and starts the installed Calibre"]
fn calibre_hover_probe() {
    let _room = the_room_to_itself();

    let Ok(list) = std::env::var("RHP_CALIBRE_PROBE") else {
        println!("set RHP_CALIBRE_PROBE to one or more paths, separated by ';'");
        return;
    };

    let bounds = ScreenBounds {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    };
    let dpi = 96;
    let (cursor_x, cursor_y) = (900, 500);

    // ORDER: preview threads enter an MTA before any WinRT/WIC call
    // (`src/ui/preview_window/load_dispatch.rs::spawn_load_worker`,
    // `src/ui/preview_window/pin_install.rs::pin_media_load`,
    // `src/ui/preview_window/event_loop.rs::run_preview_window`); this test thread must do the same
    // before `Windows.Data.Pdf` or WIC reads a page (`pdf_preview::initialize_apartment`,
    // `wic_image::initialize_apartment`).
    pdf_preview::initialize_apartment();
    wic_image::initialize_apartment();

    for path in list
        .split(';')
        .map(str::trim)
        .filter(|path| !path.is_empty())
    {
        let path = PathBuf::from(path);
        println!("\n--- {} ---", path.display());

        let claimed = crate::CONFIG
            .lock()
            .map(|config| crate::formats::lists::CALIBRE.claims(&path, &config))
            .unwrap_or(false);

        println!(
            "kinds: calibre list = {claimed}, engine ebook = {}, engine available = {}",
            calibre_formats::is_engine_ebook(&path),
            calibre_render::available()
        );
        println!(
            "state: refused = {}, page = {:?}, render due = {}",
            calibre_render::refused(&path),
            calibre_render::rendered_page(&path),
            calibre_render_is_due(&path)
        );

        let scale = effective_preview_scale(&path, current_hover_scales());
        println!("scale: {scale:?}");
        println!(
            "measure before the page: {:?} — the spinner's own box is {}",
            media_dimensions(&path, bounds, dpi, TEST_SCREEN_HEIGHT),
            office_preview::WAITING_BOX
        );

        // Ask Calibre for this hover's page as the loop would; `0` = probe generation tag. `None`
        // unless `calibre_render_is_due`: `is_engine_ebook`, Calibre enabled, engine installed, not
        // refused, no page yet.
        let Some(_waiting) = request_calibre_render(&path, 0) else {
            println!("request: nothing — the engine is not asked about this file");
            continue;
        };

        // ORDER: poll every 250 ms until a page lands, the engine refuses, or the 300 s cap.
        let started = Instant::now();
        let mut page = None;
        while page.is_none()
            && !calibre_render::refused(&path)
            && started.elapsed() < Duration::from_secs(300)
        {
            std::thread::sleep(Duration::from_millis(250));
            page = calibre_render::rendered_page(&path);
        }

        println!(
            "engine: page = {:?}, refused = {}, after {:?}",
            page,
            calibre_render::refused(&path),
            started.elapsed()
        );

        if let Some(page) = &page {
            println!(
                "page: {} bytes, {:?} — previewed from {:?}",
                std::fs::metadata(page).map(|meta| meta.len()).unwrap_or(0),
                pdf_preview::page_dimensions(page),
                pdf_preview::book_page(page)
            );
        }

        // Replay, as the loop does when the page lands: measure again from the page, place, load.
        let Some(dimensions) = media_dimensions(&path, bounds, dpi, TEST_SCREEN_HEIGHT) else {
            println!("measure after the page: nothing — the hover shows no preview");
            continue;
        };
        println!("measure after the page: {dimensions:?}");

        let Some(layout) = compute_mouse_layout(
            cursor_x,
            cursor_y,
            HoverPlacement {
                orig_dims: dimensions,
                avoid: None,
                follow_cursor: false,
                bypass_placement: false,
                preview_scale: scale,
                at_the_pointer_corner: false,
            },
            bounds,
            dpi,
        ) else {
            println!("layout: none — the hover shows no preview");
            continue;
        };
        println!(
            "layout: {}x{} at ({}, {}), free room {}x{}",
            layout.preview_w,
            layout.preview_h,
            layout.pos_x,
            layout.pos_y,
            layout.max_width,
            layout.max_height
        );

        let cancel = Arc::new(AtomicBool::new(false));
        let started = Instant::now();
        match load_media(
            &path,
            layout.max_width,
            layout.max_height,
            scale,
            dpi,
            TEST_SCREEN_HEIGHT,
            // Probe load: `None` text scale (configuration's `Font Size`,
            // `text_font_scale_percent`, no reader override), `resume_at = 0` (first frame),
            // `remember = true` (cache as a hover does; see `load_media`).
            None,
            Arc::clone(&cancel),
            0,
            true,
        ) {
            Some(media) => println!(
                "loaded: {}x{}, {} frame(s), in {:?}",
                media.current_width(),
                media.current_height(),
                media.frames.len(),
                started.elapsed()
            ),
            None => println!(
                "loaded: nothing — the hover blinks, in {:?}",
                started.elapsed()
            ),
        }
    }
}

/// Manual sliding-window probe for the streaming animation queue: writes a 40-frame 1024x1024 GIF
/// (~160 MB decoded, above `ANIMATION_RETAINED_BYTES` = 128 MB) to the temp dir, loads it through
/// `load_animated_gif` at 1920x1080, advances it for 12 s and logs held/loaded/released frames,
/// advances and wraps each second. Ignored: writes and decodes a large GIF.
/// XREF: `src/ui/preview_window/animated.rs::load_animated_gif`,
/// `src/ui/preview_window/media_types.rs::ANIMATION_RETAINED_BYTES`.
#[test]
#[ignore = "builds an animation larger than the retained window of its own"]
fn sliding_window_probe() {
    use image::codecs::gif::{GifEncoder, Repeat};
    use image::{Delay, Frame, Rgba, RgbaImage};
    use std::io::BufWriter;

    let path = std::env::temp_dir().join("rhp-sliding-window-probe.gif");
    let (side, frame_count, delay_ms) = (1024u32, 40u32, 40u32);

    {
        let file = File::create(&path).expect("a file to write the probe animation to");
        let mut encoder = GifEncoder::new_with_speed(BufWriter::new(file), 30);
        encoder.set_repeat(Repeat::Infinite).expect("looping");
        for index in 0..frame_count {
            let shade = (index * 251 / frame_count) as u8;
            let image = RgbaImage::from_pixel(side, side, Rgba([shade, 40, 255 - shade, 255]));
            encoder
                .encode_frame(Frame::from_parts(
                    image,
                    0,
                    0,
                    Delay::from_numer_denom_ms(delay_ms, 1),
                ))
                .expect("a frame");
        }
    }

    let decoded_mb = u64::from(side) * u64::from(side) * 4 * u64::from(frame_count) / 1048576;
    println!(
        "\n--- {} ({} frames, {} MB decoded) ---",
        path.display(),
        frame_count,
        decoded_mb
    );

    let cancel = Arc::new(AtomicBool::new(false));
    let Some(mut media) = load_animated_gif(
        &path,
        1920,
        1080,
        PreviewScale::Percent(100),
        Arc::clone(&cancel),
        0,
    ) else {
        println!("load: None");
        return;
    };

    let start = Instant::now();
    let mut last_frame = media.current_frame;
    let mut advances = 0usize;
    let mut wraps = 0usize;
    let mut next_log = Instant::now();

    while start.elapsed() < Duration::from_secs(12) {
        if media.advance_frame() {
            advances += 1;
            if media.current_frame <= last_frame {
                wraps += 1;
            }
            last_frame = media.current_frame;
        }

        if Instant::now() >= next_log {
            next_log = Instant::now() + Duration::from_millis(1000);
            println!(
                "  t={:>5.2}s frame={:<4} held={:<4} loaded={:<5} released={:<5} advances={} wraps={}",
                start.elapsed().as_secs_f32(),
                media.current_frame,
                media.frames.len(),
                media.is_fully_loaded(),
                media.frames_were_released(),
                advances,
                wraps
            );
        }

        std::thread::sleep(Duration::from_millis(4));
    }

    println!(
        "after 12s: advances={} wraps={} frame={} held={}",
        advances,
        wraps,
        media.current_frame,
        media.frames.len()
    );
    media.cancel_background_work();
    let _ = std::fs::remove_file(&path);
}
