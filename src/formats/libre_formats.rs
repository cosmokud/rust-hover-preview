//! Files previewed by an external render engine rather than an in-app reader.
//!
//! LibreOffice imports document formats (word processing, spreadsheets, presentations,
//! drawings) via Document Liberation Project libraries/filters and converts a page to PDF (see
//! `src/engines/libreoffice_render.rs`; Office documents can fall back to it or another render
//! engine via `src/formats/office_formats.rs::page_engine`). `[libre]` is deliberately narrower
//! than the engine's reach:
//!
//! - No plain-text names (`.txt`, `.csv`, `.html`, `.rtf`, ...); those stay in `[text]` and are
//!   read/highlighted by the text preview. Old/engine-only binary formats (`.wpd`, `.wps`,
//!   `.abw`, `.sda`, ...) belong here; modern Office names live in `[office]` and route through
//!   `office_formats` (`engine_page_kind` below handles the engine fallback).
//! - No name another list claims, with two shared exceptions: `dxf` is also in `[f3d]` and the
//!   body decides 3D vs 2D (`src/formats/model_formats/dxf.rs::is_3d`,
//!   `src/formats/routing.rs::claim_libre` / `claim_models`); `dif` is also in `[ffmpeg]`, where
//!   a DV signature in `src/formats/content_type/signatures.rs` wins as video, a text head goes
//!   to `Libre` (`src/formats/content_type/matchers.rs::spreadsheet_or_dv_stream`), and other
//!   binaries fall to list order (`video` before `libre`). `cdr` is `[libre]`-only (moved out of
//!   `[design]`; the content
//!   signature recognizes RIFF `CDR` and classifies it as `Libre`; old design-list configs
//!   migrate via `src/formats/lists/built_ins.rs::DESIGN_EXTENSIONS_WITH_CDR`).
//! - Only names an installed filter registry actually reads (no `.swf`, `.epub`, `.qxp`, ...;
//!   see `src/formats/lists/built_ins.rs::DEFAULT_LIBRE_EXTENSIONS`).
//!
//! The list is a row of `crate::formats::lists` (`src/formats/lists/list_store.rs::LIBRE`);
//! defaults and older shipped lists live in `src/formats/lists/built_ins.rs`.

use crate::config::config::{OfficeEngine, PreviewType};
use crate::formats::content_type::{Content, Probe};
use crate::formats::lists;
use crate::CONFIG;
use std::path::Path;

/// Kind under which an engine-drawn page for `path` is shown: `Some(PreviewType::Libre)` for
/// `[libre]` documents, `Some(PreviewType::Document)` for Office documents the engine draws,
/// `None` when the render engine is not asked about the file.
///
/// CONTRACT: bytes-first classification (`content_type::of_reaching_config`):
/// - `Content::Kind(Libre)` -> `Some(Libre)`; any other `Kind` or `Foreign` -> `None` (a picture
///   under a document name is rejected).
/// - `Content::Unknown` -> `[libre]` name list claims -> `Some(Libre)`; else
///   `src/formats/office_formats.rs::page_engine(path)` decides: `Some(Document)` only when it
///   returns a render engine (`LibreOffice`, `OnlyOffice`, `WordCraft`, `GridCraft`,
///   `DeckCraft`), not `MicrosoftOffice`. `page_engine` combines the latched choice
///   (`src/config/config/engines_in_effect.rs::office_engine_in_effect`) with machine
///   availability. Office containers (OOXML zip, OLE) classify `Unknown`, so the name/list or
///   `page_engine` decides them.
///
/// `[libre]` pages show as `Libre`; Office pages the engine draws show as `Document`, not
/// `Libre` (`src/ui/preview_window/engine_render.rs::libre_render_is_due`).
/// NOT a gate: callers still check `PreviewType::enabled` and engine availability; the same
/// question is asked of a preview already on screen when a switch is thrown.
/// Probe-reusing form (no `Probe::read`): `engine_page_kind_with_probe`.
/// Callers: `src/ui/preview_window/engine_render.rs::{libre_render_is_due,external_engine_for}`,
/// `src/engines/libreoffice_render.rs` request gate, `src/engines/pdf_viewer.rs`, engine tests.
pub fn engine_page_kind(path: &Path) -> Option<PreviewType> {
    engine_page_kind_classified(path, crate::formats::content_type::of_reaching_config(path))
}

/// Probe-reusing form of `engine_page_kind`: classifies the `Probe` the caller already read
/// (`content_type::answer(&probe, &config)` against one short `CONFIG` snapshot clone) instead of
/// `of_reaching_config`'s `Probe::read(path)` — zero entry reads.
///
/// CONTRACT: same answer as `engine_page_kind` for the same file and config; a poisoned `CONFIG`
/// snapshot answers `Content::Unknown` (the `[libre]` list / `page_engine` still decide), matching
/// `of_reaching_config`.
/// Caller: `src/ui/preview_window/engine_render.rs::libre_render_is_due_with_probe` from
/// `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with`.
pub fn engine_page_kind_with_probe(probe: &Probe) -> Option<PreviewType> {
    engine_page_kind_classified(probe.path(), content_of_probe(probe))
}

/// Shared body of `engine_page_kind` and `engine_page_kind_with_probe` with the content answer
/// already in hand.
/// GOTCHA: the `[libre]` list check and `page_engine` each take their own short `CONFIG` lock;
/// neither is held across the other.
fn engine_page_kind_classified(path: &Path, content: Content) -> Option<PreviewType> {
    match content {
        Content::Kind(PreviewType::Libre) => return Some(PreviewType::Libre),
        Content::Kind(_) | Content::Foreign => return None,
        Content::Unknown => {}
    }

    if CONFIG
        .lock()
        .is_ok_and(|config| lists::LIBRE.claims(path, &config))
    {
        return Some(PreviewType::Libre);
    }

    // Office document is the engine's only where `page_engine` picks a render engine (not
    // Microsoft Office's own application); avoids a second rendering under the app's page
    // (see `src/formats/office_formats.rs::page_engine`).
    matches!(
        crate::formats::office_formats::page_engine(path),
        Some(
            OfficeEngine::LibreOffice
                | OfficeEngine::OnlyOffice
                | OfficeEngine::WordCraft
                | OfficeEngine::GridCraft
                | OfficeEngine::DeckCraft
        )
    )
    .then_some(PreviewType::Document)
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

    /// Default `[libre]` list contains no name claimed by the checked lists (image, vector,
    /// office, video/ffmpeg, text, file names; candidates not claimed by any are skipped).
    /// `cdr` is asserted present in `[libre]` only (old `DESIGN_EXTENSIONS_WITH_CDR` configs
    /// migrate; see `src/formats/lists/built_ins.rs::DEFAULT_DESIGN_EXTENSIONS`).
    #[test]
    fn holds_no_name_another_kind_already_reads() {
        let config = crate::config::config::AppConfig::default();

        for name in [
            "photo.png",
            "photo.jpg",
            "texture.tga",
            "drawing.svg",
            "drawing.emf",
            "print.eps",
            "report.pdf",
            "notes.txt",
            "readme.md",
            "page.html",
            "data.csv",
            "styled.rtf",
            "report.docx",
            "book.xlsx",
            "slides.pptx",
            "font.ttf",
            "bundle.zip",
            "animation.swf",
        ] {
            let path = std::path::Path::new(name);
            let claimed = crate::formats::lists::IMAGE.claims(path, &config)
                || crate::formats::lists::VECTOR.claims(path, &config)
                || crate::formats::lists::OFFICE.claims(path, &config)
                || crate::formats::video_formats::matches_any_video_list(path, &config)
                || crate::formats::lists::TEXT.claims(path, &config)
                || crate::formats::lists::NAMES.claims(path, &config);

            if !claimed {
                continue;
            }

            assert!(
                !crate::formats::lists::LIBRE.claims(path, &config),
                "`{name}` is read by another kind, so the engine is not asked about it"
            );
        }

        assert!(
            crate::formats::lists::LIBRE.claims(std::path::Path::new("logo.cdr"), &config),
            "a CorelDRAW document is in this list only, not the design list: the engine \
             draws the drawing"
        );
    }

    /// Default `[libre]` list holds the engine-only document names asserted here (old
    /// word processors/spreadsheets/presentations, Visio, OpenDocument, ...). Exceptions to
    /// "only list": `dxf` is shared with `[f3d]` (body decides) and `dif` with `[ffmpeg]`
    /// (head guard decides); `cdr` is `[libre]`-only.
    #[test]
    fn holds_the_documents_no_reader_of_this_app_takes() {
        let config = crate::config::config::AppConfig::default();

        for name in [
            "letter.wpd",
            "letter.wps",
            "letter.abw",
            "letter.sxw",
            "letter.lwp",
            "ledger.123",
            "ledger.wk4",
            "sheet.gnumeric",
            "talk.sdd",
            "talk.sxi",
            "poster.pub",
            "plan.vsdx",
            "drawing.dxf",
            "drawing.cdr",
            "document.odt",
            "sheet.ods",
            "slides.odp",
            "drawing.odg",
            "letter.pages",
            "book.odb",
            "drawing.wpg",
            "drawing.vstx",
            "drawing.pm6",
            "drawing.pmd",
        ] {
            assert!(
                crate::formats::lists::LIBRE.claims(std::path::Path::new(name), &config),
                "`{name}` is one of the engine's documents"
            );
        }
    }

    /// Names no installed LibreOffice import filter declares are absent from `[libre]`; each
    /// was read from an installed engine's filter registry (`share/registry/*.xcd`). `swf` is
    /// the dangerous one: its filter chain spins a core without writing a page; `epub` is
    /// export-only (see `src/formats/lists/built_ins.rs::DEFAULT_LIBRE_EXTENSIONS`).
    #[test]
    fn hands_over_no_name_the_engine_has_no_filter_for() {
        let config = crate::config::config::AppConfig::default();

        for name in [
            "book.swf",
            "book.epub",
            "poster.qxp",
            "poster.pm3",
            "poster.pm4",
            "poster.pm5",
            "plan.vssm",
            "plan.vst",
            "plan.vstm",
            "plan.vtx",
            "plan.vsx",
            "note.agd",
            "note.fhd",
            "letter.jtd",
            "letter.jtt",
            "plot.plt",
            "picture.pxl",
            "text.rl",
            "talk.sdp",
            "drawing.sgf",
            "drawing.sgl",
            "letter.uof",
            "sheet.uop",
            "sheet.uos",
            "letter.uot",
            "drawing.vor",
        ] {
            assert!(
                !crate::formats::lists::LIBRE.claims(std::path::Path::new(name), &config),
                "`{name}` is a name no filter of the engine's declares"
            );
        }
    }

    /// Bytes outrank name in `engine_page_kind`: a RIFF/CDR container under `.bin` (a name
    /// `[f3d]` claims) -> `Some(Libre)`; an absent `drawing.cdr` -> `Unknown` content ->
    /// `[libre]` name -> `Some(Libre)`; PNG bytes under `report.docx` -> `Kind(Images)` -> `None`.
    /// GOTCHA: mutates process-wide `CONFIG.libre_extensions` to defaults without restoring.
    #[test]
    fn a_page_the_engine_draws_answers_with_the_kind_it_is_shown_under() {
        if let Ok(mut config) = crate::CONFIG.lock() {
            config.libre_extensions = crate::formats::lists::sanitize_extension_list(
                crate::formats::lists::DEFAULT_LIBRE_EXTENSIONS,
            );
        }

        let folder = std::env::temp_dir().join("rust-hover-preview-engine-page-kind");
        std::fs::create_dir_all(&folder).expect("a test folder");

        // CorelDRAW RIFF container under `.bin` (a name `[f3d]` claims): the signature in
        // `src/formats/content_type/signatures.rs` names `cdr`, which claims `Libre` by content.
        let renamed = folder.join("drawing.bin");
        std::fs::write(&renamed, b"RIFF\x00\x00\x00\x00CDR6").expect("a written drawing");
        assert_eq!(
            engine_page_kind(&renamed),
            Some(PreviewType::Libre),
            "a CorelDRAW drawing is the engine's to draw, whatever it is called"
        );

        // Under its own list's name (no file on disk): content `Unknown`, so `[libre]` claims it.
        assert_eq!(
            engine_page_kind(&folder.join("drawing.cdr")),
            Some(PreviewType::Libre),
            "a name of the engine's own list is its document too"
        );

        // PNG bytes under `.docx`: `Content::Kind(Images)` -> `engine_page_kind` returns `None`.
        let picture = folder.join("report.docx");
        std::fs::write(&picture, [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A])
            .expect("a written picture");
        assert_eq!(
            engine_page_kind(&picture),
            None,
            "a picture under a document's name is not a document for this engine"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// INVARIANT: each Office document has one page owner: `engine_page_kind` returns
    /// `Some(Document)` exactly where `office_formats::page_engine` picks a render engine
    /// (`LibreOffice`, `OnlyOffice`, `WordCraft`, `GridCraft`, `DeckCraft`), and `None` where it
    /// picks `MicrosoftOffice`.
    /// - `office_engine = MicrosoftOffice`: app installed -> `page_engine` returns
    ///   `MicrosoftOffice` -> `None`; app not installed -> `page_engine` falls back to
    ///   `LibreOffice` -> `Some(Document)` (even if LibreOffice is not installed).
    /// - `office_engine = ArtCraft`: expands to the family member (`WordCraft`/`GridCraft`/
    ///   `DeckCraft`); with that member available (`cli_office_render::available(member)`)
    ///   `page_engine` returns it -> `Some(Document)`.
    ///
    /// CONTRACT: expectations are computed from machine answers (`app_installed`,
    /// `cli_office_render::available`), never from fixed install state. Both engines drawing a
    /// page was a smaller engine page under the real one; neither is a hover waiting on a page
    /// nobody was asked to draw.
    #[test]
    fn an_office_document_is_one_engine_or_the_others() {
        // `CONFIG` and `latch_engines()` state are process-wide; the suite room serializes
        // tests that seed them (see `src/ui/preview_window/tests.rs::the_room_to_itself`).
        let _room = crate::ui::preview_window::tests::the_room_to_itself();

        // Pin the choice that asks the machine (`MicrosoftOffice`) rather than whatever
        // `config.ini` holds.
        if let Ok(mut config) = CONFIG.lock() {
            config.office_engine = OfficeEngine::MicrosoftOffice;
        }

        // `page_engine` reads the latched choice, not live config: `latch_engines()` copies
        // `CONFIG` into `IN_EFFECT` (`src/config/config/engines_in_effect.rs::latch_engines`).
        crate::config::config::latch_engines();

        let folder = std::env::temp_dir().join("rust-hover-preview-office-engine-choice");
        std::fs::create_dir_all(&folder).expect("a test folder");

        for name in ["report.docx", "ledger.xlsx", "talk.pptx"] {
            let path = folder.join(name);
            std::fs::write(&path, b"PK\x03\x04\x00\x00\x00\x00").expect("a written document");

            let installed = crate::formats::office_formats::app_installed(&path);
            assert_eq!(
                engine_page_kind(&path),
                (!installed).then_some(PreviewType::Document),
                "`{name}`: the render engine draws it exactly where the application that owns \
                 the format is not installed"
            );
        }

        // ArtCraft has no engine of its own: `OfficeEngine::for_document` expands it to the
        // family member (`WordCraft`/`GridCraft`/`DeckCraft`); with that member available
        // `page_engine` returns it and `engine_page_kind` returns `Some(Document)`.
        if let Ok(mut config) = CONFIG.lock() {
            config.office_engine = OfficeEngine::ArtCraft;
        }
        crate::config::config::latch_engines();

        for (name, member) in [
            ("report.docx", OfficeEngine::WordCraft),
            ("ledger.xlsx", OfficeEngine::GridCraft),
            ("talk.pptx", OfficeEngine::DeckCraft),
        ] {
            let path = folder.join(name);

            if crate::engines::cli_office_render::available(member) {
                assert_eq!(
                    engine_page_kind(&path),
                    Some(PreviewType::Document),
                    "`{name}`: with its ArtCraft member here, the choice asks that member"
                );
            }
        }

        if let Ok(mut config) = CONFIG.lock() {
            config.office_engine = OfficeEngine::MicrosoftOffice;
        }
        crate::config::config::latch_engines();

        let _ = std::fs::remove_dir_all(&folder);
    }
}
