//! `[ebook]` page-half names: the extensions (plus the Illustrator header special case)
//! that make an `[ebook]` file a PDF page rather than a comic plate.
//!
//! `PreviewType::Ebook` covers two halves that draw a page at `scales.ebook` over
//! `Backdrop::Image`: a PDF drawn from page 1 by `src/readers/pdf_preview.rs`, and a comic
//! container (`cbz` zip of plates, `cbr` rar of plates, `cbc` zip of per-comic folders with
//! a `comics.txt` index) whose first plate is decoded by `src/readers/comic_preview.rs`.
//!
//! Both halves' names live in the `[ebook] extensions` row of `crate::formats::lists`
//! (`lists::EBOOK`; built-in `src/formats/lists/built_ins.rs::DEFAULT_EBOOK_EXTENSIONS`:
//! `cbc,cbr,cbz,epdf,pdf,pdfa`). The list cannot tell a page from a comic, so `page_spelling`
//! answers only which `[ebook]` names are PDF spellings: `pdf`, `pdfa`, `epdf`. An
//! Illustrator `.ai` saved with PDF compatibility is a fourth page shape, checked by content
//! in `src/readers/pdf_preview.rs::is_pdf_file_in_of`; `ai` belongs to `[design]`, not
//! `[ebook]`.

use crate::formats::text_formats;
use std::path::Path;

/// Whether `path` is named with one of `[ebook]`'s three PDF page spellings: `pdf`, `pdfa`,
/// `epdf`, matched lowercase through `text_formats::lookup_extension` (dot files read like
/// every list lookup; `PDF` equals `pdf`). CONTRACT: name check only, not list membership:
/// `src/readers/pdf_preview.rs::is_pdf_file_in_of` pairs this with
/// `text_formats::matches_configured_extension` for the list's answer (and handles `.ai`
/// by header, never here).
pub(crate) fn page_spelling(path: &Path) -> bool {
    matches!(
        text_formats::lookup_extension(path).as_deref(),
        Some("pdf") | Some("pdfa") | Some("epdf")
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::config::config::AppConfig;
    use crate::formats::lists;

    /// The three spellings are the whole of what `page_spelling` accepts, matched through
    /// `lookup_extension`: case-insensitive, a double-dot name (`book..pdf`) still exposing
    /// extension `pdf`, while no extension, a longer extension (`draw.pdf.gzip`) or `.pdfx`
    /// is not a spelling.
    #[test]
    fn a_page_is_named_by_one_of_three_spellings() {
        for name in [
            "book.pdf",
            "report.pdfa",
            "encapsulated.epdf",
            "REPORT.PDF",
            "book..pdf",
        ] {
            assert!(
                page_spelling(Path::new(name)),
                "`{name}` is one of the three spellings the PDF reader draws"
            );
        }

        for name in [
            "chapter.cbz",
            "book.epub",
            "notes.txt",
            "pdf",
            ".pdfx",
            "draw.pdf.gzip",
        ] {
            assert!(
                !page_spelling(Path::new(name)),
                "`{name}` is not one of the three: a comic is the other half of the kind, and a \
                 name with no extension or a longer one is not a spelling"
            );
        }
    }

    /// The `[ebook]` list holds no name another kind already claims (a name in two lists makes
    /// preview depend on `CLAIMS` order rather than the name). This is this row's copy of the
    /// drift check; `src/formats/routing/tests.rs` owns the authoritative two-list table.
    #[test]
    fn holds_no_name_another_kind_already_reads() {
        let config = AppConfig::default();

        let claimed_elsewhere = |path: &Path| {
            lists::IMAGE.claims(path, &config)
                || lists::VECTOR.claims(path, &config)
                || lists::DESIGN.claims(path, &config)
                || lists::FONT.claims(path, &config)
                || lists::LIBRE.claims(path, &config)
                || lists::MAGICK.claims(path, &config)
                || crate::formats::video_formats::matches_any_video_list(path, &config)
                || lists::ARCHIVE.claims(path, &config)
                || lists::OFFICE.claims(path, &config)
                || lists::PEAZIP.claims(path, &config)
                || lists::CALIBRE.claims(path, &config)
                || lists::TEXT.claims(path, &config)
                || lists::NAMES.claims(path, &config)
        };

        for name in [
            "photo.png",
            "drawing.svg",
            "report.docx",
            "notes.txt",
            "bundle.zip",
        ] {
            let path = Path::new(name);
            assert!(
                claimed_elsewhere(path),
                "`{name}` is read by another kind, so this expectation is written the wrong way round"
            );
            assert!(
                !lists::EBOOK.claims(path, &config),
                "`{name}` is read by another kind, so this list does not carry it"
            );
        }

        // `cbz` was moved off `[archive]` to `[ebook]`: it must be claimed here and not by
        // ARCHIVE, or one file would have two answers depending on order.
        let comic = Path::new("chapter.cbz");
        assert!(
            lists::EBOOK.claims(comic, &config),
            "a comic is this list's own name"
        );
        assert!(
            !lists::ARCHIVE.claims(comic, &config),
            "and it is not the archive list's any more: one name, one answer"
        );

        // Two books not this app's at all: `lit` is Calibre's (ebook engine page) and `chm`
        // is Peazip's (listing engine, immediate) - the reason `chm` is not Calibre's is the
        // wait, not the format.
        for (name, claimed_by_calibre) in [("book.lit", true), ("help.chm", false)] {
            let path = Path::new(name);
            assert_eq!(
                lists::CALIBRE.claims(path, &config),
                claimed_by_calibre,
                "`{name}`: whether the ebook engine is the one asked about it"
            );
            assert!(
                lists::PEAZIP.claims(path, &config) != claimed_by_calibre,
                "`{name}` and the listing engine are the other way round"
            );
            assert!(
                !lists::EBOOK.claims(path, &config),
                "`{name}` is not read here, so it is not a book of this kind either"
            );
        }
    }

    /// The `[ebook]` list holds the three PDF page spellings and three comic containers
    /// (`cbz`, `cbr`, `cbc`): `page_spelling` separates the page half from the comic half; a
    /// name in neither half (`epub`) is not claimed.
    #[test]
    fn holds_the_pages_and_the_comics() {
        let list = lists::EBOOK.built_in();
        let config = AppConfig::default();

        for name in ["book.pdf", "report.pdfa", "encapsulated.epdf"] {
            let path = Path::new(name);
            assert!(
                lists::EBOOK.claims(path, &config),
                "`{name}` is a page this list carries"
            );
            assert!(
                page_spelling(path) && text_formats::matches_configured_extension(path, &list),
                "and it is one of the three spellings the reader of a page draws it with"
            );
        }

        for name in ["chapter.cbz", "chapter.cbr", "collection.cbc"] {
            let path = Path::new(name);
            assert!(
                lists::EBOOK.claims(path, &config),
                "`{name}` is a comic this app reads itself"
            );
            assert!(
                !page_spelling(path),
                "and no spelling here asks the page reader for it: a comic is the other half"
            );
        }

        // A name that is in neither half is neither: what the list does not hold is not a book.
        assert!(!lists::EBOOK.claims(Path::new("book.epub"), &config));
    }

    /// `page_spelling` is paired with the caller-supplied list - the form the hook uses with
    /// the configuration already held, avoiding a second `CONFIG` lock on that thread (see
    /// `src/readers/pdf_preview.rs::is_pdf_file_in`).
    #[test]
    fn asks_for_the_pdf_names_of_the_list_it_is_given() {
        let list = lists::EBOOK.built_in();

        for name in ["book.pdf", "report.pdfa", "encapsulated.epdf"] {
            assert!(
                page_spelling(Path::new(name))
                    && text_formats::matches_configured_extension(Path::new(name), &list),
                "`{name}` is a page the PDF reader draws"
            );
        }

        assert!(
            !page_spelling(Path::new("chapter.cbz")),
            "a comic is the other half of this list and not a page of it"
        );
        assert!(
            !lists::EBOOK.built_in().iter().any(|entry| entry == "epub"),
            "and a book the ebook engine converts is not this list's at all"
        );
    }

    /// A hand-added `[ebook]` name that is not one of the three page spellings (`myalbum`) is
    /// carried by the list but not by `page_spelling`, so `src/formats/routing.rs::page_of`
    /// leaves it to the comic half; whether its container holds pictures is
    /// `src/readers/comic_preview.rs`'s decision.
    #[test]
    fn a_name_added_by_hand_is_asked_of_the_reader_that_reads_it() {
        let added = lists::sanitize_extension_list("cbc,cbr,cbz,myalbum,pdf,pdfa,epdf");

        assert!(
            text_formats::matches_configured_extension(Path::new("book.myalbum"), &added),
            "a name the list holds and the PDF reader has no spelling for is carried"
        );
        assert!(
            !page_spelling(Path::new("book.myalbum")),
            "and the PDF reader is not asked about it"
        );
        assert!(page_spelling(Path::new("book.pdf")));
    }
}
