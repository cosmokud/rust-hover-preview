//! Ebook formats handed to an installed Calibre rather than read by this app.
//!
//! This app draws two book formats itself as a page under `PreviewType::Ebook`:
//! `src/readers/pdf_preview.rs` (PDF page 1 via Windows.Data.Pdf) and
//! `src/readers/comic_preview.rs` (comic containers `cbz`/`cbr`/`cbc`, first plate).
//! Everything else in `[calibre] extensions` is converted by Calibre's `ebook-convert` to a
//! PDF that `src/engines/calibre_render.rs` keeps through `src/engines/document_cache.rs`
//! and the PDF reader draws. `PreviewType::Calibre` shares `PreviewType::Ebook`'s gate
//! (`ebook_preview_enabled`), scale (`scales.ebook`) and backdrop (`Backdrop::Image`):
//! XREF `src/config/config/setting_types.rs::PreviewType::enabled_in`,
//! `src/ui/preview_window/preview_scale.rs`, `src/formats/routing.rs::backdrop_of`.
//!
//! The engine is the user's own installation, never bundled or linked: `ebook-convert.exe`
//! under the Windows installer's `Calibre2` folder (Program Files and Program Files (x86)),
//! or a portable `calibre/ebook-convert.exe` beside `config.ini` or beside the app
//! executable; `PATH` is not searched (`src/engines/calibre_render.rs::converter`).
//!
//! INVARIANT: `[calibre] extensions` is the row `lists::CALIBRE` of `crate::formats::lists`
//! (the one table every kind's list is a row of). `config.ini` holds the user's edited list;
//! the built-in list is `src/formats/lists/built_ins.rs::DEFAULT_CALIBRE_EXTENSIONS`:
//! `azw,azw3,azw4,djvu,epub,fb2,htmlz,lit,lrf,mobi,pml,prc,snb,tcr`.
//!
//! Built-in list groups:
//! - Kindle/Mobipocket `azw`, `azw3`, `azw4`, `mobi`, `prc`: Palm databases carrying `BOOK`
//!   at 60, `MOBI` at 64 and a non-zero record count; bytes match
//!   `src/formats/content_type/matchers.rs::is_mobipocket`.
//! - `lit` (Microsoft Reader, OLE compound + LZX), `epub` (zip with stored `mimetype` entry
//!   `application/epub+zip`), `fb2` (`<?xml` + `<FictionBook`), `djvu` (`AT&TFORM` +
//!   `DJVU`/`DJVM`/`DJVI`), `lrf` (`L\0R\0F\0\0\0`): signed in
//!   `src/formats/content_type/signatures.rs::SIGNATURES`; `lit` has no signature and falls
//!   through to `lists::CALIBRE`.
//! - `htmlz` (zip), `pml` and `tcr` (text), `snb` (SQLite): no usable head; answered by name
//!   in `src/formats/content_type/probe.rs::KIND_BY_NAME` (`ebook(...)` entries).
//!
//! Deliberately absent; full reasoning and tradeoffs in `TODO.md` section "Unsupported
//! Calibre File Format":
//! - Names another list already claims (one name, one route): `cbz`/`cbr`/`cbc` (`[ebook]`),
//!   `docx` (`[office]`), `odt` and `pdb` (`[libre]`), `html`/`rtf`/`txt` (text lists), `pdf`
//!   (own PDF reader), `chm` (`[peazip]`: the listing answers immediately, whereas a Calibre
//!   page takes 2-3 s and is given up knowingly).
//! - `rb`: Rocket eBook to Calibre, Ruby source to everyone else; `[text]` claims it.
//! - `tpz` (Calibre detects and refuses) and `kfx` (third-party plugin only): not readable by
//!   the engine, so asking costs a conversion.
//! - `lrx`: protected Sony LRF spelling not declared by Calibre's LRF input plugin.
//!
//! A book renamed to an unlisted extension is still Calibre's when its bytes match one of
//! the signatures above (`.mobi`, `.epub`, `.djvu`, `.fb2`, `.lrf`). A name the engine
//! cannot convert leaves a refusal mark in `document_cache` for
//! `src/engines/document_cache.rs::REFUSAL_TTL` (120 s), so a bad list entry is retried
//! after the mark ages out rather than remembered forever.

use crate::config::config::PreviewType;
use crate::formats::content_type::{Content, Probe};
use crate::CONFIG;
use std::path::Path;

/// Re-export of `lists::DEFAULT_CALIBRE_EXTENSIONS` for `src/engines/calibre_render.rs`
/// tests, which still reach it as `crate::formats::calibre_formats::DEFAULT_CALIBRE_EXTENSIONS`.
/// XREF: `src/formats/lists/built_ins.rs::DEFAULT_CALIBRE_EXTENSIONS`.
#[cfg(test)]
pub use crate::formats::lists::DEFAULT_CALIBRE_EXTENSIONS;

/// Whether Calibre is the engine asked about `path`: a `[calibre]` name, or a book its
/// bytes identify as Calibre's under any name (e.g. a `.mobi` renamed `.dat`).
///
/// CONTRACT: `src/formats/content_type/probe.rs::of_reaching_config` is asked first:
/// `Kind(Calibre)` => true; any other `Kind` or `Foreign` => false (bytes outrank name);
/// `Unknown` => `lists::CALIBRE.claims` under a short `CONFIG` lock (poisoned lock => false).
/// NOT a gate: callers check `PreviewType::Calibre.enabled()` (shares `ebook_preview_enabled`),
/// e.g. `src/ui/preview_window/engine_render.rs::calibre_render_is_due`;
/// `src/engines/calibre_render.rs::request` checks this plus `available()` and trusts its
/// caller for the gate. Same bytes-then-name shape as `libre_formats::engine_page_kind` and
/// `peazip_formats::is_engine_archive`. Probe-reusing form (no `Probe::read`):
/// `is_engine_ebook_with_probe`.
pub fn is_engine_ebook(path: &Path) -> bool {
    is_engine_ebook_classified(path, content_of(path))
}

/// Probe-reusing form of `is_engine_ebook`: classifies the already-read `probe` through
/// `content_type::answer(&probe, &config)` against one short `CONFIG` snapshot clone (poisoned
/// -> `Content::Unknown`; a poisoned lock on the later `CALIBRE.claims` guard answers `false`)
/// — zero entry reads.
///
/// CONTRACT: same answer as `is_engine_ebook` for the same file and config.
/// Caller: `src/ui/preview_window/engine_render.rs::calibre_render_is_due_with_probe` from
/// `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with`.
pub fn is_engine_ebook_with_probe(probe: &Probe) -> bool {
    is_engine_ebook_classified(probe.path(), content_of_probe(probe))
}

/// Shared body of `is_engine_ebook` and `is_engine_ebook_with_probe` with the content answer in
/// hand.
fn is_engine_ebook_classified(path: &Path, content: Content) -> bool {
    match content {
        Content::Kind(PreviewType::Calibre) => true,
        Content::Kind(_) | Content::Foreign => false,
        Content::Unknown => CONFIG
            .lock()
            .map(|config| crate::formats::lists::CALIBRE.claims(path, &config))
            .unwrap_or(false),
    }
}

/// Bridge to `content_type::of_reaching_config`: `CONFIG` is snapshot-cloned under a short
/// lock, the guard dropped, then the file's entry/head is read and classified against the
/// clone; the lock is never held across disk I/O. Shared by the four engine tiers (calibre,
/// libre, magick, peazip) via their single-arg forms (`of_reaching_config`); each also has a
/// probe-reusing `*_with_probe` form that classifies through
/// `src/formats/content_type/probe.rs::answer` instead. XREF:
/// `src/formats/content_type/probe.rs::of_reaching_config`.
fn content_of(path: &Path) -> Content {
    crate::formats::content_type::of_reaching_config(path)
}

/// Classify an already-read `probe` under one `CONFIG` snapshot clone: the guard is dropped
/// before `content_type::answer` runs (`src/formats/content_type/probe.rs::of_reaching_config`
/// has the same ORDER), and a poisoned lock answers `Content::Unknown` (no lists consulted).
fn content_of_probe(probe: &Probe) -> Content {
    let Ok(config) = CONFIG.lock().map(|config| config.clone()) else {
        return Content::Unknown;
    };

    crate::formats::content_type::answer(probe, &config)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The built-in `[calibre]` list holds no name another kind or list already reads:
    /// `rb` (text), `cbz` (ebook), `odt`/`pdb` (libre), `txt`/`html`/`rtf` (text),
    /// `docx` (office), `pdf` (own PDF reader) are all claimed elsewhere.
    #[test]
    fn holds_no_name_another_kind_already_reads() {
        let config = crate::config::config::AppConfig::default();

        let claimed_elsewhere = |path: &Path| {
            crate::formats::lists::IMAGE.claims(path, &config)
                || crate::formats::lists::VECTOR.claims(path, &config)
                || crate::formats::lists::DESIGN.claims(path, &config)
                || crate::formats::lists::FONT.claims(path, &config)
                || crate::formats::lists::LIBRE.claims(path, &config)
                || crate::formats::lists::MAGICK.claims(path, &config)
                || crate::formats::video_formats::matches_any_video_list(path, &config)
                || crate::formats::lists::ARCHIVE.claims(path, &config)
                || crate::formats::lists::OFFICE.claims(path, &config)
                || crate::formats::lists::EBOOK.claims(path, &config)
                || crate::formats::lists::PEAZIP.claims(path, &config)
                || crate::formats::lists::TEXT.claims(path, &config)
                || crate::formats::lists::NAMES.claims(path, &config)
        };

        for name in [
            "book.rb",
            "comic.cbz",
            "letter.odt",
            "notes.txt",
            "page.html",
            "report.docx",
            "report.pdf",
            "styled.rtf",
        ] {
            let path = Path::new(name);
            assert!(
                claimed_elsewhere(path),
                "`{name}` is read by another kind, so this expectation is written the wrong way round"
            );
            assert!(
                !crate::formats::lists::CALIBRE.claims(path, &config),
                "`{name}` is read by another kind, so the engine is not asked about it"
            );
        }

        // `pdf` is on the `[ebook]` list (drawn by `src/readers/pdf_preview.rs`), not on
        // `[calibre]`, so the ebook engine is not asked about it. `[ebook]`'s two halves are
        // PDF pages here and comic plates read by `src/readers/comic_preview.rs`.
        let pdf = Path::new("report.pdf");
        assert!(
            crate::readers::pdf_preview::is_pdf_file(pdf),
            "a PDF is this app's own to draw"
        );
        assert!(
            !crate::formats::lists::CALIBRE.claims(pdf, &config),
            "so the engine is not asked about one either"
        );

        // `lit`, gained by `[calibre]`, is a page only this engine draws. Its neighbour `chm`
        // was in `[calibre]` for one build and is back on `[peazip]`: the page is right but
        // the 2-3 second wait is not (see `src/formats/peazip_formats.rs`).
        let book = Path::new("book.lit");
        assert!(
            crate::formats::lists::CALIBRE.claims(book, &config),
            "a Microsoft Reader book is a page only this engine can draw"
        );
        assert!(
            !crate::formats::lists::PEAZIP.claims(book, &config),
            "and it is not the listing engine's any more: one name, one answer"
        );

        let help = Path::new("help.chm");
        assert!(
            crate::formats::lists::PEAZIP.claims(help, &config),
            "a compiled help file is the listing engine's, which answers immediately"
        );
        assert!(
            !crate::formats::lists::CALIBRE.claims(help, &config),
            "and it is not this engine's: a help file is not a page to wait two seconds for"
        );

        // `.pdb` is claimed by `[libre]` (the render engine's filters read Palm ebooks), not
        // `[calibre]`, so the two engines are not both asked about one file.
        let palm = Path::new("book.pdb");
        assert!(
            crate::formats::lists::LIBRE.claims(palm, &config),
            "a Palm ebook is the render engine's, by the name that lists it"
        );
        assert!(
            !crate::formats::lists::CALIBRE.claims(palm, &config),
            "and not this engine's, so the two cannot both be asked about one file"
        );
    }

    /// The built-in `[calibre]` list holds the ebook formats nothing else here opens:
    /// Kindle/Mobipocket (`azw`, `azw3`, `azw4`, `mobi`, `prc`), `epub`, `fb2`, `djvu`,
    /// `lrf`, and the name-answered `htmlz`, `pml`, `snb`, `tcr` (`lit` is tested above).
    #[test]
    fn holds_the_ebooks_no_reader_here_opens() {
        let config = crate::config::config::AppConfig::default();

        for name in [
            "book.azw",
            "book.azw3",
            "book.azw4",
            "book.mobi",
            "book.prc",
            "book.epub",
            "book.fb2",
            "book.djvu",
            "book.lrf",
            "book.htmlz",
            "book.pml",
            "book.snb",
            "book.tcr",
        ] {
            assert!(
                crate::formats::lists::CALIBRE.claims(Path::new(name), &config),
                "`{name}` is one of the engine's ebooks"
            );
        }
    }

    /// A hand-edited list entry that is not a bare extension (`book*.azw`) or is empty is
    /// dropped; entries are trimmed, lowercased and deduplicated by `sanitize_extension_list`.
    #[test]
    fn reads_a_list_of_bare_extensions() {
        let extensions =
            crate::formats::lists::sanitize_extension_list(" .MOBI , epub,,book*.azw ,epub,tcr");

        assert_eq!(extensions, vec!["mobi", "epub", "tcr"]);
    }

    /// `is_engine_ebook` asks bytes before name: a Mobipocket database renamed `.dat` is
    /// Calibre's, a PNG renamed `.mobi` is not (`Kind(Images)` wins), and a name no signature
    /// recognizes (`tcr`) is answered by `content_type`'s name table before the list.
    #[test]
    fn asks_the_engine_about_a_file_by_its_bytes_before_its_name() {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.calibre_extensions = crate::formats::lists::sanitize_extension_list(
                crate::formats::lists::DEFAULT_CALIBRE_EXTENSIONS,
            );
        }

        let folder = std::env::temp_dir().join("rust-hover-preview-calibre-engine-ebook");
        std::fs::create_dir_all(&folder).expect("a test folder");

        // Mobipocket Palm database: type `BOOK` at offset 60, creator `MOBI` at 64, and
        // record count 1 at 76 (big-endian); `is_mobipocket` matches these.
        let renamed = folder.join("book.dat");
        std::fs::write(&renamed, mobipocket()).expect("a written book");
        assert!(
            is_engine_ebook(&renamed),
            "a book the engine reads is its to convert, whatever it is called"
        );

        // A picture under a book's name: PNG bytes answer `Kind(Images)` first, so no
        // engine is started for it.
        let picture = folder.join("cover.mobi");
        std::fs::write(&picture, [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A])
            .expect("a written picture");
        assert!(
            !is_engine_ebook(&picture),
            "a file whose bytes are another kind's is not the engine's"
        );

        // `book.tcr` has no signature bytes; `probe::read` falls through to `kind_by_name`
        // (`KIND_BY_NAME` has `ebook("tcr")`), so it answers Calibre by name.
        std::fs::write(folder.join("book.tcr"), b"a compressed text, of a sort")
            .expect("a written file");
        assert!(
            is_engine_ebook(&folder.join("book.tcr")),
            "a name the list carries is the engine's, whatever the bytes say"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// Test fixture: 94-byte Mobipocket header: `Book` at 0, `BOOK` at 60, `MOBI` at 64,
    /// big-endian record count 1 at 76, and the record-0 `MOBI` magic at 78.
    fn mobipocket() -> Vec<u8> {
        let mut header = vec![0u8; 78 + 16];
        header[..4].copy_from_slice(b"Book");
        header[60..64].copy_from_slice(b"BOOK");
        header[64..68].copy_from_slice(b"MOBI");
        header[76..78].copy_from_slice(&1u16.to_be_bytes());
        header[78..82].copy_from_slice(b"MOBI");
        header
    }
}
