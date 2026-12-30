use super::*;
use crate::config::config::OfficeEngine;

/// Engine names for the two Office engines, as callers pass them (`OfficeEngine::as_str`):
/// `document_cache::key` is keyed by name, not enum, so any engine name can share the cache.
fn office() -> &'static str {
    OfficeEngine::MicrosoftOffice.as_str()
}

/// LibreOffice engine name (`"libreoffice"`); a ranged engine for the hover/whole split.
fn libre() -> &'static str {
    OfficeEngine::LibreOffice.as_str()
}

/// Write a small source file `name` into the shared test cache folder (`document_cache::folder`
/// under `cfg(test)`); unique names keep parallel tests apart.
fn document(name: &str) -> PathBuf {
    let folder = std::env::temp_dir().join("rust-hover-preview-document-tests");
    std::fs::create_dir_all(&folder).expect("a test folder");

    let path = folder.join(name);
    std::fs::write(&path, b"a document").expect("a written document");

    path
}

/// `key` is a pure function of document path, length/mtime (the version) and engine name: stable
/// for the same version, different for another engine, and different after a rewrite.
#[test]
fn keys_a_page_by_the_document_its_version_and_its_engine() {
    let source = document("keyed.docx");

    let first = key(&source, office());
    assert_eq!(first, key(&source, office()));
    assert_ne!(
        first,
        key(&source, libre()),
        "the engine that drew it is part of the page's name"
    );

    std::fs::write(&source, b"a longer document").expect("a rewritten document");
    assert_ne!(
        first,
        key(&source, office()),
        "a document saved again is another page"
    );

    let _ = std::fs::remove_file(&source);
}

/// Round trip: `page` is `None` before `store`, finds the kept page afterwards, returns `None`
/// for an engine that did not draw it, and returns `None` after `forget`.
#[test]
fn keeps_reads_and_forgets_a_page() {
    let source = document("held.docx");

    assert!(
        page(&source, office()).is_none(),
        "nothing is kept before anything is drawn"
    );

    let kept = store(&source, office(), PageKind::Pdf, b"%PDF-1.7 a page").expect("a kept page");
    assert_eq!(kept.kind, PageKind::Pdf);
    assert_eq!(
        std::fs::read(&kept.path).expect("a page to read"),
        b"%PDF-1.7 a page"
    );

    let found = page(&source, office()).expect("the page just kept");
    assert_eq!(found.path, kept.path);

    assert!(
        page(&source, libre()).is_none(),
        "the engine that did not draw it has no page for the document"
    );

    forget(&source, office());
    assert!(
        page(&source, office()).is_none(),
        "a page given up is not one to be found"
    );

    let _ = std::fs::remove_file(&source);
}

/// `whole_engine(libre())` (`"libreoffice-full"`) and `"libreoffice"` are two keys for one
/// document version: each lookup returns its own artifact; forgetting the whole keeps the first page.
#[test]
fn keeps_a_whole_document_apart_from_the_first_page() {
    let source = document("whole-and-first.docx");
    let whole = whole_engine(libre());

    let first = store(&source, libre(), PageKind::Pdf, b"%PDF-1.7 the first page")
        .expect("a kept first page");
    let everything = store(
        &source,
        &whole,
        PageKind::Pdf,
        b"%PDF-1.7 the whole document",
    )
    .expect("a kept whole document");

    assert_ne!(first.path, everything.path, "two artifacts, two names");
    assert_eq!(
        page(&source, libre()).expect("the first page").path,
        first.path,
        "the hover reads its own page back"
    );
    assert_eq!(
        page(&source, &whole).expect("the whole document").path,
        everything.path,
        "the pin reads the whole document back"
    );

    forget(&source, &whole);
    assert!(
        page(&source, &whole).is_none(),
        "the whole document given up is gone"
    );
    assert_eq!(
        page(&source, libre()).expect("the first page still").path,
        first.path,
        "and the first page it stood beside is untouched"
    );

    forget(&source, libre());
    let _ = std::fs::remove_file(&source);
}

/// Refusal marks are per engine and expire: `false` before `refuse`, `true` for the marking
/// engine only; once the index entry's `left` is past `REFUSAL_TTL`, `refused` answers `false` and
/// deletes the `<key>.none` file.
#[test]
fn reads_a_refusal_until_it_ages_out() {
    let source = document("refused.cdr");

    assert!(
        !refused(&source, libre()),
        "nothing is marked before an engine has been asked"
    );

    refuse(&source, libre());
    assert!(refused(&source, libre()));
    assert!(
        !refused(&source, office()),
        "one engine's refusal is not another's"
    );

    // Age the in-memory index entry past `REFUSAL_TTL`; `refused` trusts this `left` (seeded from
    // the mark file's mtime by `FolderIndex::of` on first folder read).
    let refused_key = key(&source, libre());
    let marker = folder()
        .expect("a folder")
        .join(format!("{refused_key}.{REFUSED_SUFFIX}"));

    with_index(&folder().expect("a folder"), |index| {
        let Some(IndexEntry::Refused { left }) = index.entries.get_mut(&refused_key) else {
            panic!("the mark just left");
        };

        *left = SystemTime::now() - REFUSAL_TTL - Duration::from_secs(1);
    });

    assert!(!refused(&source, libre()));
    assert!(!marker.is_file(), "and the mark is gone with the answer");

    let _ = std::fs::remove_file(&source);
}

/// `prune_folder` trims least-recently-used first (fresh folder: `last_used` = file mtime) and
/// never removes the `held` key; with `limit = 0` only the held page survives, so a zero budget
/// means "nothing kept between hovers", not "no page shown".
#[test]
fn gives_up_the_page_that_was_read_longest_ago() {
    let folder = std::env::temp_dir()
        .join("rust-hover-preview-document-tests")
        .join("pruned");
    let _ = std::fs::remove_dir_all(&folder);
    std::fs::create_dir_all(&folder).expect("a test folder");

    let older = folder.join("older.pdf");
    let newer = folder.join("newer.pdf");
    for (path, seconds) in [(&older, 60), (&newer, 30)] {
        write_whole(path, b"%PDF-1.7 a page").expect("a written page");
        std::fs::File::options()
            .write(true)
            .open(path)
            .expect("a page")
            .set_modified(SystemTime::now() - Duration::from_secs(seconds))
            .expect("a page read that long ago");
    }

    // Budget fits exactly the newer page's size; LRU eviction removes the older one.
    let one_page = std::fs::metadata(&newer).expect("a page").len();
    prune_folder(&folder, one_page, None);
    assert!(!older.is_file(), "the page read longest ago goes");
    assert!(newer.is_file(), "and the one read most recently stays");

    // A zero limit relies on the held-key exemption: a hover's waiting page is never trimmed.
    prune_folder(&folder, 0, Some("newer"));
    assert!(
        newer.is_file(),
        "the page a hover is waiting for is not given up"
    );

    prune_folder(&folder, 0, None);
    assert!(!newer.is_file(), "nothing is kept between hovers");
}

/// `size` returns `None` until a page is stored, then the stored PNG's dimensions `(64, 32)`;
/// it is memoized per document+version+engine key in `SIZES`, so another engine has no size.
#[test]
fn reads_and_remembers_a_pages_size() {
    let source = document("sized.png");

    assert_eq!(size(&source, office()), None);

    store(&source, office(), PageKind::Png, &png_bytes(64, 32)).expect("a kept page");

    assert_eq!(size(&source, office()), Some((64, 32)));
    assert_eq!(
        size(&source, libre()),
        None,
        "and by nothing about another engine"
    );

    let _ = std::fs::remove_file(&source);
}

/// Minimal single-colour RGBA PNG fixture of `width` x `height` pixels (image crate encoder).
fn png_bytes(width: u32, height: u32) -> Vec<u8> {
    let mut written = std::io::Cursor::new(Vec::new());
    image::RgbaImage::from_pixel(width, height, image::Rgba([10, 20, 30, 255]))
        .write_to(&mut written, image::ImageFormat::Png)
        .expect("a written slide");

    written.into_inner()
}

/// The four engines `document_cache::is_office_engine` names (`microsoft_office`, `libreoffice`,
/// `onlyoffice`, `wordcraft`) prefix page names with `<engine>-`; other names such as `calibre`
/// keep the bare hash.
#[test]
fn an_office_pages_name_carries_its_engine() {
    let source = document("tagged.docx");

    for engine in [office(), libre()] {
        let kept = store(&source, engine, PageKind::Pdf, b"%PDF-1.7 a page").expect("a kept page");
        let name = kept
            .path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .expect("a page name");
        assert!(
            name.starts_with(&format!("{engine}-")),
            "`{name}` says which engine drew it"
        );
        forget(&source, engine);
    }

    for engine in [
        OfficeEngine::OnlyOffice.as_str(),
        OfficeEngine::WordCraft.as_str(),
    ] {
        let kept = store(&source, engine, PageKind::Pdf, b"%PDF-1.7 a page").expect("a kept page");
        let name = kept
            .path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .expect("a page name");
        assert!(
            name.starts_with(&format!("{engine}-")),
            "`{name}` says which engine drew it"
        );
        forget(&source, engine);
    }

    let other = store(&source, "calibre", PageKind::Pdf, b"%PDF-1.7 a page").expect("a kept page");
    let name = other
        .path
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .expect("a page name");
    assert!(
        !name.contains('-'),
        "`{name}` is another engine's page and keeps the bare hash"
    );
    forget(&source, "calibre");

    let _ = std::fs::remove_file(&source);
}

/// `clear_index` (called by the away timer, `src/app/away_flush.rs`) clears `SIZES` beside the
/// folder index, so a page size is re-read from its file instead of surviving the index drop.
#[test]
fn clearing_the_index_gives_the_page_sizes_back_too() {
    let source = document("cleared-size.docx");
    let page_key = key(&source, office());
    SIZES
        .lock()
        .expect("page sizes")
        .insert(page_key.clone(), (640, 480));
    assert!(SIZES.lock().expect("page sizes").get(&page_key).is_some());

    clear_index();

    assert!(
        SIZES.lock().expect("page sizes").get(&page_key).is_none(),
        "the page-size memo is emptied beside the folder index"
    );
    let _ = std::fs::remove_file(&source);
}
