use super::*;

/// CONTRACT (`src/ui/preview_window/pointer.rs::preview_pointer_hold` step 3): a waiting hover
/// holds the pointer through the hovered item's `POINTER_ITEM_BOX`, not the spinner's box: the
/// spinner sits at the hand and follows it, so its own box is one the pointer can never leave.
#[test]
fn holds_the_pointer_through_the_item_a_wait_is_for() {
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    // Spinner region at the pointer; hovered item box one row away.
    let spinner = (100, 100, 136, 136);
    POINTER_HOLD_REGIONS.publish(&[spinner]);
    publish_pointer_item_box((100, 200, 300, 220));

    WAITING_PREVIEW_HOLDING.store(true, Ordering::Release);
    assert!(
        !preview_pointer_hold(118, 118),
        "the spinner's own box is not a hold"
    );
    assert!(
        preview_pointer_hold(150, 210),
        "the item the wait is for holds the pointer"
    );
    assert!(
        !preview_pointer_hold(150, 230),
        "a pointer below that item has left the file it was waiting for"
    );

    // GOTCHA: no published item box -> not a hold (reverse of `pointer_item_holds`'s no-box ->
    // true). A hold makes the hook leave the mouse alone, so it is taken only on an answer.
    clear_pointer_item_box();
    assert!(
        !preview_pointer_hold(150, 210),
        "a wait with no item box of its own holds nothing"
    );

    // Flag cleared -> not a hold, even with the spinner region still published in
    // `POINTER_HOLD_REGIONS`.
    WAITING_PREVIEW_HOLDING.store(false, Ordering::Release);
    assert!(
        !preview_pointer_hold(118, 118),
        "nothing is holding the pointer"
    );

    clear_pointer_hold();
}

/// `src/ui/preview_window/pointer.rs::engine_page_holds` = `runs && (box_holds(x, y, rect) ||
/// dragging)`: a running engine page holds the pointer through the engine's rect and through a
/// drag that began inside it (the drag may orbit off the page).
///
/// Rect and drag are passed as arguments, not read from process state: they are the hook's
/// outside-world answers (`ENGINE_PAGE_RUNS`/`ENGINE_PAGE_DRAG`, `preview_screen_rect` in
/// `preview_pointer_hold`); this test pins the rule they are fed into.
#[test]
fn a_page_that_runs_holds_the_pointer_where_the_engine_drew_it() {
    // Engine window rect `(left, top, right, bottom)`.
    let page = (200, 150, 600, 450);

    assert!(
        engine_page_holds(400, 300, page, true, false),
        "a pointer standing on a page that runs is the user working on the page"
    );
    assert!(
        !engine_page_holds(600, 450, page, true, false),
        "a point on the far corner is outside a half-open box"
    );
    assert!(
        !engine_page_holds(700, 300, page, true, false),
        "a pointer that has left the page has left the preview it was holding"
    );

    // GOTCHA: non-running engine documents - SVG drawing, font specimen, HTML with `render_html`
    // off - pass `runs == false` and are never held: pointer arrival dismisses them like any
    // preview (`cursor_preview_hover`).
    assert!(
        !engine_page_holds(400, 300, page, false, false),
        "a document that does not run holds nothing, the pointer dismisses it as before"
    );
    assert!(
        !engine_page_holds(400, 300, page, false, true),
        "and a drag standing on one is not a hold either — the page was never there to drag"
    );

    // Drag latch: a pointer far outside the page rect is still held while `dragging` is set.
    assert!(
        engine_page_holds(900, 700, page, true, true),
        "a drag begun on the page holds the pointer wherever the page's own view has taken it"
    );
}

/// CONTRACT (`src/ui/preview_window/media_types.rs::hover_is_shown`): while pinned,
/// `PreviewMessage::Show`/`ShowKeyboard` are dropped, including hovers replayed from the hover
/// record (`src/ui/preview_window/hover_session.rs::current_show`); pin-owned messages (`Pin`,
/// `Hide`) pass.
#[test]
fn a_hover_is_not_shown_while_a_preview_is_pinned() {
    let hover = PreviewMessage::Show(PathBuf::from("D:\\Pictures\\cat.png"), 100, 200, None);
    let keyboard = PreviewMessage::ShowKeyboard(
        PathBuf::from("D:\\Pictures\\cat.png"),
        100,
        200,
        300,
        220,
        None,
        false,
    );

    assert!(
        hover_is_shown(&hover, false),
        "a hover is shown while no preview is pinned"
    );
    assert!(
        !hover_is_shown(&hover, true),
        "and none is shown while one is, however the hover was asked for"
    );
    assert!(
        !hover_is_shown(&keyboard, true),
        "a keyboard hover is a hover"
    );
    assert!(
        hover_is_shown(&PreviewMessage::Hide, true),
        "while the pin's own take-down is not one"
    );
    assert!(
        hover_is_shown(
            &PreviewMessage::Pin {
                path: PathBuf::from("D:\\Pictures\\cat.png"),
                rect: (100, 200, 300, 220),
                arriving: true,
            },
            true
        ),
        "nor is the take-up that puts a window up"
    );
}

/// CONTRACT (`src/ui/preview_window/pointer.rs::pointer_item_holds`): half-open hit test against
/// the published `crate::app::seam::POINTER_ITEM_BOX`; a point outside is a hover that moved on.
/// No published box -> `true` (no constraint):
/// `src/ui/preview_window/pointer.rs::clear_pointer_item_box` withdraws it for keyboard hovers,
/// and an unread item is never held to a stale box.
#[test]
fn holds_a_reveal_to_the_item_the_hover_was_resolved_from() {
    let _stand_in = POINTER_STAND_IN
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    publish_pointer_item_box((100, 200, 300, 220));

    assert!(pointer_item_holds(100, 200), "the item's own corner holds");
    assert!(pointer_item_holds(299, 219), "and so does its far one");
    assert!(
        !pointer_item_holds(99, 210),
        "a point past its left edge does not"
    );
    assert!(!pointer_item_holds(150, 220), "nor one a row below it");

    clear_pointer_item_box();
    assert!(
        pointer_item_holds(0, 0),
        "an item nothing was read for holds anything"
    );
}

/// One hover of one file: the `Show` arm's hover questions in its order (`HoverFacts::read`,
/// `effective_preview_scale_of`, `page_is_on_the_way_with`, `video_probe_due`, `media_dimensions_of`,
/// `measure_waiting`, `is_video`). XREF: `src/ui/preview_window/event_loop.rs` `Show` arm, where
/// `waiting_spinner = page_is_on_the_way_with(&hover.probe)`.
fn ask_as_the_show_arm_does(path: &Path, bounds: ScreenBounds, dpi: u32) {
    let hover = HoverFacts::read(path);

    let _ = effective_preview_scale_of(&hover, hover.scales);
    let _ = page_is_on_the_way_with(&hover.probe);
    let _ = video_probe_due(&hover);
    let _ = media_dimensions_of(&hover, path, bounds, dpi, TEST_SCREEN_HEIGHT);
    let _ = measure_waiting(path);
    let _ = hover.is_video();
}

/// One hover of one file costs one directory-entry read for the questions that take `&hover`:
/// `HoverFacts::read` holds the single `content_type::Probe::read` and they reuse its fields.
///
/// WHY: each hover question used to probe separately (~20 `fs::metadata` calls per hover, on the
/// preview message-pump thread where a pin's caption also dispatches).
///
/// UNIT: per-thread `ENTRY_READS` in `src/formats/content_type/probe.rs` counts `Probe::read`;
/// `count_entry_reads_from_now` resets it, `entry_reads` reads it, this fixture pins it to 1.
/// `page_is_on_the_way_with(&hover.probe)` hands the hover's probe to every engine tier
/// (`src/ui/preview_window/engine_render.rs::*_render_is_due_with_probe`), whose format predicates
/// classify through `content_type::answer(&probe, &config)` with no second `Probe::read`; the
/// Document bytes-outrank-name guard answers from the same probe too
/// (`content_names_another_kind_of`, not `content_names_another_kind`/`HoverFacts::read`).
#[test]
fn a_hover_reads_the_files_entry_once() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-one-probe");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let picture = folder.join("tomcat.png");
    write_test_png(&picture, false);

    // Fresh path: remove and rewrite so `HEADS`/`ANSWERS` (keyed path+mtime+len) hold nothing for
    // this version.
    let _ = std::fs::remove_file(&picture);
    write_test_png(&picture, false);

    crate::formats::content_type::count_entry_reads_from_now();
    ask_as_the_show_arm_does(&picture, bounds(), TEST_DPI);
    let reads = crate::formats::content_type::entry_reads();

    assert_eq!(
        reads, 1,
        "six questions about one file, and the file's directory entry read {reads} times"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A sideways-stored picture is measured at its drawn shape: `picture_dimensions` applies EXIF
/// orientation via `oriented_size`, matching `src/ui/preview_window/load.rs::load_static_image`.
/// WHY: a box measured from stored dimensions mismatches the drawn frame (placed beside the name,
/// the larger frame covered the pointer, closing the hover).
#[test]
fn a_hover_measures_a_sideways_picture_as_the_shape_it_is_drawn_at() {
    let before = CONFIG.lock().ok().map(|config| config.metadata_exif);
    if let Ok(mut config) = CONFIG.lock() {
        config.metadata_exif = true;
    }

    let folder = std::env::temp_dir().join("rust-hover-preview-oriented-box");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("sideways.jpg");

    // 4x2 stored JPEG (landscape).
    let picture = image::RgbImage::from_fn(4, 2, |x, y| image::Rgb([x as u8, y as u8, 7]));
    picture
        .save_with_format(&path, image::ImageFormat::Jpeg)
        .expect("a written picture");

    // APP1 EXIF after SOI: orientation 6 -> drawn 2x4.
    let mut bytes = std::fs::read(&path).expect("the picture");
    bytes.splice(2..2, exif_with_orientation(6));
    std::fs::write(&path, bytes).expect("the picture with its EXIF");

    assert_eq!(
        picture_dimensions(&path),
        Some((2, 4)),
        "the box is the drawn shape, not the stored one"
    );

    if let (Ok(mut config), Some(before)) = (CONFIG.lock(), before) {
        config.metadata_exif = before;
    }
    let _ = std::fs::remove_dir_all(&folder);
}

/// Builds an `APP1` EXIF segment carrying one TIFF orientation tag (`0x0112`): big-endian segment
/// length (includes itself), little-endian TIFF header, one IFD entry; spliced after JPEG SOI.
fn exif_with_orientation(orientation: u16) -> Vec<u8> {
    let mut tiff = Vec::new();
    tiff.extend_from_slice(b"II*\0");
    tiff.extend_from_slice(&8u32.to_le_bytes());
    tiff.extend_from_slice(&1u16.to_le_bytes());
    tiff.extend_from_slice(&0x0112u16.to_le_bytes());
    tiff.extend_from_slice(&3u16.to_le_bytes());
    tiff.extend_from_slice(&1u32.to_le_bytes());
    tiff.extend_from_slice(&orientation.to_le_bytes());
    tiff.extend_from_slice(&[0, 0]);
    tiff.extend_from_slice(&0u32.to_le_bytes());

    let mut segment = vec![0xFF, 0xE1];
    segment.extend_from_slice(&((tiff.len() + 2 + 6) as u16).to_be_bytes());
    segment.extend_from_slice(b"Exif\0\0");
    segment.extend_from_slice(&tiff);

    segment
}

/// The same file read once for the whole hover: routing by `HoverFacts::read` answers every
/// question, not one probe per question.
///
/// Fixture: PNG bytes under a `.docx` name (content says picture, list name says document), so
/// byte-routed and name-routed answers differ.
#[test]
fn one_reading_answers_the_same_questions_six_readings_did() {
    let folder = std::env::temp_dir().join("rust-hover-preview-one-probe-answers");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let renamed = folder.join("report.docx");
    write_test_png(&renamed, false);

    let hover = HoverFacts::read(&renamed);

    // Bytes route Images: `routed_kind` is `Some(Images)` and `is_*` read the content kind.
    assert_eq!(hover.routed_kind(), Some(PreviewType::Images));
    assert!(!hover.is_video());
    assert!(!hover.is_audio());
    assert!(!hover.is_text());
    assert!(!hover.is_painted_page());

    // Name still claims Document (`previewed_as`), but bytes name another kind
    // (`names_another_kind`), so `office_render_is_due` is false: no Office page for a picture.
    assert!(previewed_as(&renamed, PreviewType::Document));
    assert!(hover.names_another_kind(PreviewType::Document));
    assert!(
        !office_render_is_due(&renamed, 800),
        "and no engine is started for a file whose bytes are a picture's"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A file's bytes decide its preview share, as they decide the loader and box: a picture under a
/// video/document/text name takes the picture share (`scale_of_kind(Images)`), not the name's.
/// Shares use distinct fixture values (picture 100, video 50, document/ebook FitToScreen,
/// design/vector/font/model 25); files are real PNGs so the content probe reads a header.
#[test]
fn a_share_follows_the_content_rather_than_the_name() {
    let folder = std::env::temp_dir().join("rust-hover-preview-content-share");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let scales = HoverScales {
        picture: PreviewScale::Percent(100),
        video: PreviewScale::Percent(50),
        animated: PreviewScale::Percent(100),
        document: PreviewScale::FitToScreen,
        ebook: PreviewScale::FitToScreen,
        design: PreviewScale::Percent(25),
        vector: PreviewScale::Percent(25),
        font: PreviewScale::Percent(25),
        model: PreviewScale::Percent(25),
    };

    for name in ["tomcat.mp4", "tomcat.docx", "tomcat.txt"] {
        let path = folder.join(name);
        write_test_png(&path, false);

        assert_eq!(
            effective_preview_scale(&path, scales),
            PreviewScale::Percent(100),
            "`{name}` holds a picture, so the picture's share is what it is drawn at"
        );
    }

    // Nonexistent `.pdf` (no bytes): falls back to the name (Ebook -> `ebook_scale` = FitToScreen).
    assert_eq!(
        effective_preview_scale(Path::new(r"C:\docs\report.pdf"), scales),
        PreviewScale::FitToScreen,
        "a page is still laid out at the page's share of the room"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A picture under a text name is measured as the picture, not as text (text measurement of
/// binary bytes yields nothing and the hover would never appear).
#[test]
fn a_box_follows_the_content_rather_than_the_name() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-content-box");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let path = folder.join("tomcat.txt");
    write_test_png(&path, false);

    assert!(
        picture_dimensions(&path).is_some(),
        "the fixture is a picture the header reader can measure"
    );
    // `picture_box` measures off the preview thread: the first answer is `(WAITING_BOX,
    // WAITING_BOX)` until `hold_box` caches the measured box.
    assert_eq!(
        media_dimensions(&path, bounds(), TEST_DPI, TEST_SCREEN_HEIGHT),
        Some((
            crate::readers::office_preview::WAITING_BOX,
            crate::readers::office_preview::WAITING_BOX
        )),
        "a box no read has answered for yet is the wait for it"
    );
    hold_box(
        &path,
        &file_version(&path),
        &MeasureScope::File,
        picture_dimensions(&path),
    );
    assert_eq!(
        media_dimensions(&path, bounds(), TEST_DPI, TEST_SCREEN_HEIGHT),
        picture_dimensions(&path),
        "so the box is the picture's rather than the text measure's nothing"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// A text page is measured off the preview thread (`text_box` -> `measured_off_the_tick`); the
/// hover is laid out as the `WAITING_BOX` wait until `MeasureProbed` replays it at the page box.
///
/// WHY: measuring a large text page on the preview thread blocks layout, so the spinner (due at
/// `spinner_delay_ms`, default `DEFAULT_SPINNER_DELAY_MS` = 250 ms) cannot appear at the hand
/// until the read finishes; the wait box is available at once.
#[test]
fn a_page_of_text_is_laid_out_as_the_wait_until_its_read_lands() {
    let _room = the_room_to_itself();

    let folder = std::env::temp_dir().join("rust-hover-preview-text-wait");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("long.txt");
    std::fs::write(&path, "word ".repeat(200_000)).expect("a written file");

    let hover = HoverFacts::read(&path);
    let wait = crate::readers::office_preview::WAITING_BOX;

    assert_eq!(
        media_dimensions_of(&hover, &path, bounds(), TEST_DPI, TEST_SCREEN_HEIGHT),
        Some((wait, wait)),
        "the box of a page no read has answered for is the wait for it"
    );
    assert!(
        measure_waiting(&path),
        "and the read it waits for is running"
    );

    // After the read lands, the same `media_dimensions_of` returns the measured page box (larger
    // than `WAITING_BOX` on both axes); the wait is a placeholder, not a refusal.
    let mut waited = 0;
    while measure_waiting(&path) && waited < 500 {
        std::thread::sleep(std::time::Duration::from_millis(10));
        waited += 1;
    }
    assert!(
        !measure_waiting(&path),
        "the read of a page this size is answered in five seconds"
    );
    let page = media_dimensions_of(&hover, &path, bounds(), TEST_DPI, TEST_SCREEN_HEIGHT)
        .expect("a page, measured");
    assert!(
        page.0 > wait && page.1 > wait,
        "the wait is replaced by the page's own box rather than left standing: {page:?}"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `.ts`/`.mts` are shared by `[text]` and the video lists; bytes settle them (`claim_video` ->
/// `src/formats/video_formats.rs::matches_any_video_list` -> `looks_like_mpegts`): a TypeScript
/// source stays `Text`, a transport stream is `Videos`.
///
/// WHY: a name-only answer laid a source out as an unprobed video (endless wait, box nothing
/// draws into) in hover and pin; `HoverFacts::is_video` and
/// `src/ui/preview_window/pin_swap.rs::pin_swap_awaits` read the same answer.
#[test]
fn a_shared_name_is_the_page_or_the_film_its_own_bytes_say() {
    let folder = std::env::temp_dir().join("rust-hover-preview-ts-shared-name");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // TypeScript source: MPEG-TS sync run missing -> claim_video declines -> Text.
    let source = folder.join("app.ts");
    std::fs::write(&source, b"export const answer: number = 42;\n").expect("a source");

    let hover = HoverFacts::read(&source);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Text));
    assert!(hover.is_text(), "a TypeScript source is a page");
    assert!(!hover.is_video(), "and not a film");
    assert!(
        !video_probe_due(&hover),
        "so no shape is probed for, and no wait is shown for one"
    );

    // Pin swap wait (`pin_swap_awaits`) checks `video_probe_due`; a Text source is not awaited.
    let wait = (office_preview::WAITING_BOX, office_preview::WAITING_BOX);
    assert!(
        !pin_swap_awaits(&source, wait),
        "and a pin is not held on a video's shape either"
    );

    // MPEG-TS: 0x47 sync byte at each 188-byte packet start, 4 packets (`MPEGTS_SYNC_RUN`).
    let stream = folder.join("clip.ts");
    let mut bytes = vec![0u8; 188 * 4];
    for packet in 0..4 {
        bytes[packet * 188] = 0x47;
    }
    std::fs::write(&stream, &bytes).expect("a stream");

    let hover = HoverFacts::read(&stream);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Videos));
    assert!(hover.is_video(), "a transport stream is still a film");
    assert!(!hover.is_text());

    let _ = std::fs::remove_dir_all(&folder);
}

/// Shared language/format names are settled by the head before the lists:
/// `src/formats/content_type/probe.rs::GUARDS` (`vhdl_source_or_disk_image`,
/// `spreadsheet_or_dv_stream`) gives `.vhd` text -> `Text`, `.dif` text -> `Libre`; other binary
/// stays `Unknown` so list order decides (`Peazip` for `.vhd`, `Videos` for `.dif`); a DV stream
/// is caught earlier by the `dv`/`dif` signature in `SIGNATURES`.
///
/// WHY: without the guard a VHDL `.vhd` was a PeaZip listing waited on (hover + pin), and a DIF
/// spreadsheet was a video whose shape the probe never measured (`HoverFacts::is_video`).
#[test]
fn a_name_a_language_and_a_format_share_is_the_page_the_file_is() {
    let folder = std::env::temp_dir().join("rust-hover-preview-vhd-dif-shared-names");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // VHDL source (text head, no NUL) under the disk-image name.
    let source = folder.join("design.vhd");
    std::fs::write(&source, b"library ieee;\nuse ieee.std_logic_1164.all;\n").expect("a source");

    let hover = HoverFacts::read(&source);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Text));
    assert!(hover.is_text(), "a VHDL source is a page of text");
    assert!(
        !hover.engine_archive(),
        "and not a listing an engine would be asked for"
    );
    assert!(
        hover.is_painted_page(),
        "so it is painted into its box rather than scaled"
    );
    assert!(!hover.is_video());

    // Pin swap: no `video_probe_due`, so `pin_swap_awaits` does not hold the WAITING_BOX shape.
    let wait = (office_preview::WAITING_BOX, office_preview::WAITING_BOX);
    assert!(
        !pin_swap_awaits(&source, wait),
        "and a pin is not held on a listing either"
    );

    // Dynamic-VHD `conectix` head -> `vhd` signature -> `Unknown`; list order claims Peazip.
    let image = folder.join("disk.vhd");
    std::fs::write(&image, b"conectix\x00\x00\x00\x00").expect("an image");

    let hover = HoverFacts::read(&image);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Peazip));
    assert!(hover.engine_archive(), "a disk image is the engine's");
    assert!(
        !hover.is_text(),
        "and not a page of the source it is named with"
    );

    // DIF spreadsheet: text head -> guard `Content::Kind(Libre)`.
    let sheet = folder.join("sheet.dif");
    std::fs::write(&sheet, b"TABLE\n0,1\n\"sheet\"\nVECTORS\n").expect("a spreadsheet");

    let hover = HoverFacts::read(&sheet);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Libre));
    assert!(
        !hover.is_video(),
        "a spreadsheet is not the film of that name"
    );
    assert!(
        !video_probe_due(&hover),
        "so no shape is probed for, and no wait is shown for one"
    );

    // DV stream: `1F 07 00 3F` signature wins in `SIGNATURES` -> `Videos`.
    let tape = folder.join("tape.dif");
    std::fs::write(&tape, [0x1F, 0x07, 0x00, 0x3F]).expect("a stream");

    let hover = HoverFacts::read(&tape);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Videos));
    assert!(hover.is_video());

    let _ = std::fs::remove_dir_all(&folder);
}

/// Bytes outrank the `[audio]` list too: a `.mpc` holding ImageMagick's persistent cache
/// (`id=ImageMagick`) routes `Magick` (picture), not `Audio`; a Musepack file (`MPCK` or legacy
/// `MP+`) is `Audio` in either shape. XREF: `HoverFacts::is_audio`.
#[test]
fn a_name_a_sound_and_a_picture_share_is_the_sound_or_the_picture_its_bytes_are() {
    let folder = std::env::temp_dir().join("rust-hover-preview-mpc-shared-name");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // ImageMagick persistent cache (`id=ImageMagick`) under the Musepack name.
    let cache = folder.join("cache.mpc");
    std::fs::write(&cache, b"id=ImageMagick  version=1.0\n").expect("a cache");

    let hover = HoverFacts::read(&cache);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Magick));
    assert!(
        !hover.is_audio(),
        "a picture is not the sound its own name list would play"
    );

    // Musepack SV8 (`MPCK`) and legacy (`MP+`) headers both route `Audio`.
    for (name, opening) in [
        ("song.mpc", b"MPCK\x00\x00".as_slice()),
        ("old.mpc", b"MP+\x00\x00\x00".as_slice()),
    ] {
        let sound = folder.join(name);
        std::fs::write(&sound, opening).expect("a sound");

        let hover = HoverFacts::read(&sound);
        assert_eq!(hover.routed_kind(), Some(PreviewType::Audio));
        assert!(hover.is_audio(), "{name} is the sound it opens as");
    }

    let _ = std::fs::remove_dir_all(&folder);
}

/// `HoverFacts::is_painted_page` drives both the share a kind is drawn at
/// (`effective_preview_scale_of`) and the box handed to the loader (`hover_load_target`): text,
/// in-app archive, engine-listed archive (Peazip) and audio card are painted pages; a picture is
/// not. WHY one predicate: a kind listed by hand in only one place was a listing stretched to the
/// display.
#[test]
fn a_page_is_painted_whether_this_app_read_the_archive_or_an_engine_listed_it() {
    let folder = std::env::temp_dir().join("rust-hover-preview-painted");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = |name: &str| folder.join(name);

    // Text, in-app archive (`.zip`), engine-listed archives (`.cab`, `.arc`, `.bz2` in `[peazip]`):
    // all painted pages.
    for name in [
        "notes.txt",
        "photos.zip",
        "backup.cab",
        "backup.arc",
        "readme.bz2",
    ] {
        let file = path(name);
        std::fs::write(&file, b"a file, of a sort").expect("a written file");

        assert!(
            page_is_painted(&file),
            "`{name}` is a page painted into the box it is given"
        );
    }

    // Picture: own size, not a painted page.
    let picture = path("tomcat.png");
    write_test_png(&picture, false);
    assert!(
        !page_is_painted(&picture),
        "a picture is a size of its own rather than a page"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// Content outranks the name for engine tiers: a picture under a document name gets no Office page
/// and no page wait (`office_render_is_due`, `page_is_on_the_way` false); a video under a picture
/// name is `is_video` with a probe due; text under a document name is drawn as text
/// (`is_text_preview`).
#[test]
fn a_foreign_engine_is_never_started_for_a_file_that_is_not_its_own() {
    if let Ok(mut config) = CONFIG.lock() {
        config.document_preview_enabled = true;
        config.video_preview_enabled = true;
    }

    let folder = std::env::temp_dir().join("rust-hover-preview-content-engines");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // PNG bytes under `.docx`: name claims Document, bytes route Images; no Office page, no wait.
    let renamed = folder.join("report.docx");
    write_test_png(&renamed, false);

    assert!(
        previewed_as(&renamed, PreviewType::Document),
        "the name is the document list's, which is what answered before this"
    );
    assert!(
        !office_render_is_due(&renamed, 800),
        "and the bytes are a picture's, so no page is asked of Office"
    );
    assert!(
        !page_is_on_the_way(&renamed),
        "nor is the hover placed at the pointer as the wait for one"
    );

    // MP4 `ftyp` bytes under `.png`: bytes route Videos, probe due.
    let renamed = folder.join("clip.png");
    std::fs::write(&renamed, b"\x00\x00\x00\x20ftypisom").expect("a written video");

    assert!(
        !named_as(&renamed, PreviewType::Videos),
        "the name is the picture list's, which is what answered before this"
    );
    assert!(
        HoverFacts::read(&renamed).is_video(),
        "and the bytes are a video's, so a video is what is drawn"
    );
    assert!(
        video_probe_due(&HoverFacts::read(&renamed)),
        "whose shape is probed like any other video's"
    );

    // RTF bytes under `.docx`: `named_as` false (not a text-list name), `is_text` true by content.
    let renamed = folder.join("letter.docx");
    std::fs::write(&renamed, b"{\\rtf1\\ansi\\deff0 hello}").expect("a written document");

    let listed_as_text = {
        let config = CONFIG.lock().expect("the configuration");
        crate::formats::routing::named_as(&renamed, &config, PreviewType::Text)
    };

    assert!(!listed_as_text, "the name is not one the text lists carry");
    assert!(
        is_text_preview(&renamed),
        "and the bytes are text, so text is what draws it"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// An Office document is asked of one engine only: the owning app (`MicrosoftOffice`) draws it
/// where installed (`office_formats::app_installed`), else the render engine draws it
/// (`libre_formats::engine_page_kind` == `Some(Document)`); never both, never neither.
///
/// WHY: both drawing showed the engine page at the wait box's share until Office drew over it;
/// neither drawing was a hover waiting for a page nothing asked to draw.
///
/// Machine-dependent: the expectation is written from `app_installed`; the rule is this app's.
#[test]
fn an_office_document_is_asked_of_one_engine_and_not_the_other() {
    if let Ok(mut config) = CONFIG.lock() {
        config.document_preview_enabled = true;
        // Pin `OfficeEngine::MicrosoftOffice` and default office extensions: this test asks the
        // machine (app installed?), not config.ini.
        config.office_engine = OfficeEngine::MicrosoftOffice;
        config.office_extensions = crate::formats::text_formats::sanitize_extension_list(
            crate::formats::lists::DEFAULT_OFFICE_EXTENSIONS,
        );
    }

    // `office_formats::page_engine` reads latched choices
    // (`src/config/config/engines_in_effect.rs::latch_engines`), not the live config; latch after
    // the pin.
    crate::config::config::latch_engines();

    let folder = std::env::temp_dir().join("rust-hover-preview-office-engines");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // `.docx` OOXML bytes: name-routed Document (containers classify Unknown);
    // `office_render_is_due` == installed, `engine_page_kind.is_some()` == !installed.
    let named = folder.join("report.docx");
    std::fs::write(&named, b"PK\x03\x04\x00\x00\x00\x00").expect("a written document");
    let installed = office_formats::app_installed(&named);

    assert!(
        previewed_as(&named, PreviewType::Document),
        "the name is the document list's, which is what a document is known by: every \
             format of Office's is a container, and a container says nothing about itself"
    );
    assert_eq!(
        office_render_is_due(&named, 800),
        installed,
        "the application that owns the format is asked for a page exactly where it is here"
    );
    assert_eq!(
        libre_formats::engine_page_kind(&named).is_some(),
        !installed,
        "and the render engine beside it is what draws one exactly where it is not, so a \
             document is never drawn twice and never left undrawn"
    );

    // `.bin` with zip bytes: no Office family (`app_installed` false); `engine_page_kind` None
    // (not `[libre]`, and `page_engine` has no claim on `.bin`).
    let unclaimed = folder.join("report.bin");
    std::fs::write(&unclaimed, b"PK\x03\x04\x00\x00\x00\x00").expect("a written document");

    assert!(
        !office_formats::app_installed(&unclaimed),
        "no family answers for a name like this one"
    );
    assert_eq!(
        libre_formats::engine_page_kind(&unclaimed),
        None,
        "and the render engine is not asked about it either"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// `src/ui/preview_window/load_dispatch.rs::answer_belongs_to_the_wait` = `ready_ok &&
/// shown == Some(ready_path) && pending.awaiting_engine && pending.path == ready_path`. An engine
/// folds a same-file request into work in flight, so its answer names the earlier generation and
/// is still the standing wait's own; dropping it would leave the spinner over work already done.
#[test]
fn an_engine_answer_names_the_hover_before_the_one_waiting_on_it() {
    let page = PathBuf::from(r"C:\docs\notes.docx");
    let other = PathBuf::from(r"C:\docs\other.docx");

    let load = |path: PathBuf, awaiting_engine: bool| PendingLoad {
        generation: 2,
        hide_epoch: 0,
        path,
        started: Instant::now(),
        pos_x: 0,
        pos_y: 0,
        width: 64,
        height: 64,
        room: (1920, 1040),
        spinner_shown: true,
        spinner_delay: Duration::from_millis(DEFAULT_SPINNER_DELAY_MS),
        spinner_pos: (0, 0),
        spinner_side: office_preview::WAITING_BOX,
        placement: None,
        hover_chrome_bar: HoverChromeBar::None,
        hover_info_panel: None,
        upgrade: false,
        awaiting_engine,
        engine_drawn: false,
    };

    let waiting = load(page.clone(), true);

    // Older generation, same shown file, engine wait -> belongs to the standing wait.
    assert!(answer_belongs_to_the_wait(
        &page,
        true,
        Some(page.as_path()),
        Some(&waiting)
    ));

    // `ready_ok == false` is never handed on: `answer_belongs_to_the_wait` requires success.
    assert!(!answer_belongs_to_the_wait(
        &page,
        false,
        Some(page.as_path()),
        Some(&waiting)
    ));

    // Other path, or `awaiting_engine == false` (decode/probe): not this engine answer's wait.
    assert!(!answer_belongs_to_the_wait(
        &other,
        true,
        Some(page.as_path()),
        Some(&waiting)
    ));
    assert!(!answer_belongs_to_the_wait(
        &page,
        true,
        Some(page.as_path()),
        Some(&load(page.clone(), false))
    ));

    // No pending wait, or no shown path: the hover has gone.
    assert!(!answer_belongs_to_the_wait(
        &page,
        true,
        Some(page.as_path()),
        None
    ));
    assert!(!answer_belongs_to_the_wait(
        &page,
        true,
        None,
        Some(&waiting)
    ));
}

/// `PendingLoad::follow_pointer` re-places a pending preview at a moved cursor, keeps it when the
/// cursor has not moved, and does nothing for a keyboard hover (`placement == None`).
///
/// Two separate boxes move: the preview (`pos_x/pos_y/width/height`, where media lands) and the
/// spinner (`spinner_pos/spinner_side`, `waiting_placement`'s arc at the pointer corner).
#[test]
fn a_pending_preview_follows_the_pointer() {
    let pending = |placement: Option<HoverPlacement>| PendingLoad {
        generation: 1,
        hide_epoch: 0,
        path: PathBuf::new(),
        started: Instant::now(),
        pos_x: 0,
        pos_y: 0,
        width: 0,
        height: 0,
        room: (1920, 1040),
        spinner_shown: true,
        spinner_delay: Duration::from_millis(DEFAULT_SPINNER_DELAY_MS),
        spinner_pos: (0, 0),
        spinner_side: 0,
        placement,
        hover_chrome_bar: HoverChromeBar::None,
        hover_info_panel: None,
        upgrade: false,
        awaiting_engine: false,
        engine_drawn: false,
    };
    let placement = HoverPlacement {
        orig_dims: (800, 600),
        avoid: None,
        follow_cursor: false,
        bypass_placement: false,
        preview_scale: PreviewScale::FitToScreen,
        at_the_pointer_corner: false,
    };

    let mut pl = pending(Some(placement));
    let followed = pl.follow_pointer(POINT { x: 300, y: 300 }, TEST_DPI);
    assert!(followed.preview, "placed for the cursor");
    let placed = (pl.pos_x, pl.pos_y, pl.width, pl.height);

    // Same cursor: neither box changed (`Followed { spinner: false, preview: false }`).
    assert_eq!(
        pl.follow_pointer(POINT { x: 300, y: 300 }, TEST_DPI),
        Followed {
            spinner: false,
            preview: false
        }
    );
    assert_eq!((pl.pos_x, pl.pos_y, pl.width, pl.height), placed);

    // Cursor moved: preview box changes.
    let followed = pl.follow_pointer(POINT { x: 200, y: 300 }, TEST_DPI);
    assert!(followed.preview);
    assert_ne!((pl.pos_x, pl.pos_y, pl.width, pl.height), placed);

    // Spinner box is always `WAITING_BOX` at the pointer corner (`waiting_placement`), gap
    // `logical_px(dpi, POINTER_STANDOFF_PIXELS)` off; preview keeps its own layout place and size.
    let mut waiting = pending(Some(placement));
    let followed = waiting.follow_pointer(POINT { x: 300, y: 300 }, TEST_DPI);
    assert!(followed.spinner);
    let gap = logical_px(TEST_DPI, POINTER_STANDOFF_PIXELS);
    assert_eq!(
        waiting.spinner_pos,
        (300 + gap, 300 + gap),
        "the spinner's own corner is a gap off the cursor, not under it"
    );
    assert_eq!(waiting.spinner_side, office_preview::WAITING_BOX);
    let preview = compute_mouse_layout(300, 300, placement, work_area_at(300, 300), TEST_DPI)
        .expect("a placed preview");
    assert_eq!(
        (waiting.pos_x, waiting.pos_y),
        (preview.pos_x, preview.pos_y),
        "the preview keeps the place it will arrive at"
    );
    assert_eq!(
        (waiting.width, waiting.height),
        (preview.preview_w, preview.preview_h),
        "and the box it will arrive in"
    );

    // Cursor moved: spinner follows, still `WAITING_BOX` at the same gap.
    let followed = waiting.follow_pointer(POINT { x: 500, y: 300 }, TEST_DPI);
    assert!(followed.spinner);
    assert_eq!(waiting.spinner_pos, (500 + gap, 300 + gap));
    assert_eq!(waiting.spinner_side, office_preview::WAITING_BOX);

    // Keyboard hover (`placement: None`): follows nothing; preview box stays 0.
    let mut keyboard = pending(None);
    assert_eq!(
        keyboard.follow_pointer(POINT { x: 640, y: 400 }, TEST_DPI),
        Followed {
            spinner: false,
            preview: false
        }
    );
    assert_eq!((keyboard.pos_x, keyboard.pos_y), (0, 0));
}

/// `compute_mouse_layout` applies `FitToScreenReduced(50)` through `scale_in_room` (`fit_share` on
/// the fitted scale), so the placed preview is half the `FitToScreen` one on both axes.
#[test]
fn a_layout_reduces_a_page_by_the_configured_share() {
    let page = |preview_scale: PreviewScale| HoverPlacement {
        orig_dims: (800, 600),
        avoid: None,
        follow_cursor: false,
        bypass_placement: false,
        preview_scale,
        at_the_pointer_corner: false,
    };

    let full = compute_mouse_layout(
        300,
        300,
        page(PreviewScale::FitToScreen),
        bounds(),
        TEST_DPI,
    )
    .expect("a placed page");
    let half = compute_mouse_layout(
        300,
        300,
        page(PreviewScale::FitToScreenReduced(50)),
        bounds(),
        TEST_DPI,
    )
    .expect("a placed page");

    assert_eq!(
        (full.preview_w, full.preview_h),
        (half.preview_w * 2, half.preview_h * 2)
    );
}

/// `compute_mouse_layout` with `at_the_pointer_corner` (spinner via `waiting_placement`) picks the
/// quadrant with the largest `scale_in_room`, anchors `logical_px(dpi, POINTER_STANDOFF_PIXELS)`
/// off the cursor, and skips `avoiding_text`: GOTCHA: the wait stays at the hand's corner, over
/// the hovered name, leaving the hand free to click/probe the file.
#[test]
fn places_the_waiting_spinner_at_the_pointers_own_corner() {
    let side = office_preview::WAITING_BOX;
    let name = (100, 300, 400, 320);
    let gap = logical_px(TEST_DPI, POINTER_STANDOFF_PIXELS);
    let spinner = |cursor_x: i32, cursor_y: i32| {
        compute_mouse_layout(
            cursor_x,
            cursor_y,
            HoverPlacement {
                orig_dims: (side, side),
                avoid: Some(AvoidRegion::text(name)),
                follow_cursor: false,
                bypass_placement: false,
                preview_scale: PreviewScale::Percent(100),
                at_the_pointer_corner: true,
            },
            bounds(),
            TEST_DPI,
        )
        .expect("a placed spinner")
    };

    // All quadrants fit: BR wins, `(cursor + gap, cursor + gap)`, size `side` x `side`.
    let placement = spinner(300, 300);
    assert_eq!((placement.pos_x, placement.pos_y), (300 + gap, 300 + gap));
    assert_eq!((placement.preview_w, placement.preview_h), (side, side));

    // `max_width`/`max_height` = quadrant room (`bounds.right - cursor_x - gap`,
    // `bounds.bottom - cursor_y - gap`); GOTCHA: spinner's room, not `PendingLoad::room` (the
    // display room an engine is asked for).
    assert_eq!(
        (placement.max_width, placement.max_height),
        (
            (bounds().right - 300 - gap) as u32,
            (bounds().bottom - 300 - gap) as u32,
        ),
        "the room is the corner the spinner was put in, not the display"
    );

    // Cursor near the right edge: BR quadrant has `avail_w <= 0`; BL wins, box `gap + side` left of
    // the cursor and `gap` below it.
    let placement = spinner(980, 300);
    assert_eq!(
        (placement.pos_x, placement.pos_y),
        (980 - gap - side as i32, 300 + gap)
    );
}

/// A model is another program's window (`f3d_player`), not a picture frame, so hover layout needs
/// `HoverFacts::is_a_model`: route `Models` (the `[f3d]` name list +
/// `model_formats::claims_content` head gate) AND the `Models` tray gate (`f3d_preview_enabled`).
/// `.stl` passes where the head is text starting `solid` or the binary header's LE triangle count
/// fits the file length (`84 + 50 * n`).
#[test]
fn a_model_is_named_by_its_list_and_gated_by_the_three_d_switch() {
    let folder = std::env::temp_dir().join("rust-hover-preview-model-kind");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let model = folder.join("a-mesh.stl");
    std::fs::write(&model, b"solid cube\nendsolid cube\n").expect("a model");

    let hover = HoverFacts::read(&model);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Models));
    assert!(hover.is_a_model(), "a model is drawn by the viewer");
    assert!(!hover.is_video(), "and it is not a film");
    assert!(!hover.is_text());

    // Default lists do not overlap: `.png` is in `DEFAULT_IMAGE_EXTENSIONS`, not in default
    // `DEFAULT_F3D_EXTENSIONS` (f3d reader list minus names other default lists claim), so
    // `src/formats/routing.rs::claim_models` declines it and `claim_images` claims Images.
    // GOTCHA: `claim_models` sits before `claim_images`, so a user-added `png` in `[f3d]` wins.
    let picture = folder.join("a-picture.png");
    std::fs::write(&picture, b"\x89PNG\r\n\x1a\n").expect("a picture");
    let hover = HoverFacts::read(&picture);
    assert_eq!(hover.routed_kind(), Some(PreviewType::Images));
    assert!(!hover.is_a_model());

    let _ = std::fs::remove_dir_all(&folder);
}
