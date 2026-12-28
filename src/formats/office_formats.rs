//! Which files are Office documents.
//!
//! The list of names this answers for is a row of `crate::formats::lists` — the one table
//! every kind's list is a row of, and the one place a list is written down, the built-in
//! entries and the older lists this app shipped and then changed included.

use crate::config::config::{AppConfig, OfficeEngine, OfficeFallback, DEFAULT_OFFICE_ENGINE};
use crate::CONFIG;
use std::fs::File;
use std::io::Read;
use std::path::Path;

/// The bytes a container is recognized by: an OOXML package is a zip, so it starts
/// with the local header of its first part, and a legacy document is an OLE
/// compound file with its own signature.
const CONTAINER_PROBE_BYTES: usize = 8;
const OOXML_MAGIC: [u8; 4] = [b'P', b'K', 0x03, 0x04];
const OLE_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// How a document is put together, as its own header says.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeContainer {
    /// A zip package holding the OOXML parts.
    Ooxml,
    /// An OLE compound file: Word 97-2003, Excel 97-2003 and PowerPoint 97-2003.
    Ole,
}

/// The application that renders a page for a document of this family, when the
/// render tier is asked for one.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeApp {
    Word,
    Excel,
    PowerPoint,
}

impl OfficeApp {
    /// The automation ProgID the engine is created from.
    pub fn prog_id(self) -> &'static str {
        match self {
            Self::Word => "Word.Application",
            Self::Excel => "Excel.Application",
            Self::PowerPoint => "PowerPoint.Application",
        }
    }

    /// The name the application's processes run under, which is how the engine
    /// tells the instance it started from one the user already had open.
    pub fn image_name(self) -> &'static str {
        match self {
            Self::Word => "WINWORD.EXE",
            Self::Excel => "EXCEL.EXE",
            Self::PowerPoint => "POWERPNT.EXE",
        }
    }
}

/// Which application renders a document with this name, by the family its
/// extension belongs to.
///
/// The families are matched on their prefixes rather than on the built-in list, so
/// an extension a user added — `docx2`, say — still finds its engine, and a format
/// no engine claims is answered with no preview at all.
pub fn app_for(path: &Path) -> Option<OfficeApp> {
    let extension = path.extension()?.to_str()?.to_lowercase();

    if extension.starts_with("doc") || extension.starts_with("dot") {
        return Some(OfficeApp::Word);
    }
    if extension.starts_with("xls") || extension.starts_with("xlt") {
        return Some(OfficeApp::Excel);
    }
    if extension.starts_with("ppt") || extension.starts_with("pps") || extension.starts_with("pot")
    {
        return Some(OfficeApp::PowerPoint);
    }

    None
}

/// Whether the application that draws this document's pages is installed on this machine.
///
/// It is the same test the render tier makes before it drives one — the family's ProgID,
/// which is a registry read rather than a process (see `codecs`) — and it is what decides
/// where a page comes from: an Office document whose application is here is drawn by it,
/// while one whose application is missing has no engine of its own to ask, and its page is
/// drawn by the render engine beside it instead (see `libre_formats::engine_page_kind`).
///
/// A name no family claims is answered with no, since there is nothing that could be
/// started for it: a document of that shape is one the render engine draws or one nobody
/// does.
pub fn app_installed(path: &Path) -> bool {
    app_for(path).is_some_and(|app| crate::formats::codecs::prog_id_installed(app.prog_id()))
}

/// Whether any of the three Office applications is registered on this machine.
///
/// The question `app_installed` asks of one document's family, asked of the machine instead:
/// there is no document yet where this is asked — a setting being put right at a start, a tray
/// row being greyed — and Microsoft Office as a choice is the three applications together, any
/// one of which being here is what makes the row a choice at all.
pub(crate) fn any_app_installed() -> bool {
    [OfficeApp::Word, OfficeApp::Excel, OfficeApp::PowerPoint]
        .iter()
        .any(|app| crate::formats::codecs::prog_id_installed(app.prog_id()))
}

impl OfficeEngine {
    /// Which engine is asked for this document's page under `config` and `engine`, or `None`
    /// for a name the Office list does not claim, which is nobody's to draw.
    ///
    /// The render engine is the answer where the tray has chosen it for every Office
    /// document, and where an engine is installed to be asked; without one there is nothing
    /// to ask, so the choice falls back to the application rather than to a preview that
    /// would wait for an engine that is not here. Everywhere else the application that owns
    /// the format is the answer where it is installed, and the render engine is the fallback
    /// for a family this machine has no application for.
    ///
    /// The choice and the configuration are passed in rather than read here so that the
    /// question can be asked of a file under any of them — the way `PreviewType::enabled_in`
    /// is — and so that what is answered does not depend on when it is asked; see
    /// `page_engine` for the answer the app goes by, and `engines_in_effect` for the choice
    /// it hands in.
    pub fn for_document(
        config: &AppConfig,
        engine: OfficeEngine,
        fallback: OfficeFallback,
        path: &Path,
    ) -> Option<Self> {
        if config.excludes(path) || !crate::formats::lists::OFFICE.claims(path, config) {
            return None;
        }

        // The chosen engine first, then what is behind it: an engine that does not read this
        // document at all is skipped for the next one, and one that is not installed is
        // skipped for the same reason. What a document the whole chain cannot read gets is
        // the answer this had before there was a chain: the application where it is here,
        // and LibreOffice otherwise.
        for candidate in engine_chain(engine, fallback) {
            // **ArtCraft is a choice, not a converter**: the candidate it stands for is the
            // trio member for this document's family, and it is that member which is asked
            // and keyed by — a page is never keyed `artcraft` (see `artcraft_member`).
            let candidate = match candidate {
                Self::ArtCraft => match artcraft_member(path) {
                    Some(member) => member,
                    None => continue,
                },
                candidate => candidate,
            };

            if candidate.reads(path) && candidate.available_for(config, path) {
                return Some(candidate);
            }
        }

        Some(if app_installed(path) {
            Self::MicrosoftOffice
        } else {
            Self::LibreOffice
        })
    }

    /// Whether this engine's importer reads this document at all. It is a question about the
    /// format, not about the machine: an engine that does not know a workbook is not asked for
    /// one, whatever it is installed to draw.
    fn reads(self, path: &Path) -> bool {
        match self {
            Self::MicrosoftOffice => app_for(path).is_some(),
            Self::LibreOffice => true,
            Self::OnlyOffice => onlyoffice_reads(path),
            // WordCraft is a word processor: the workbook and presentation families are not
            // its documents, whatever a command-line flag might do with them.
            Self::WordCraft => app_for(path) == Some(OfficeApp::Word),
            Self::GridCraft => app_for(path) == Some(OfficeApp::Excel),
            Self::DeckCraft => app_for(path) == Some(OfficeApp::PowerPoint),
            // Asked of a choice, never of a document — `for_document` expands the trio to
            // its member before `reads` is consulted — and answered true so the choice
            // itself never reads as a converter that knows nothing.
            Self::ArtCraft => true,
        }
    }

    /// Whether there is an installation of this engine to ask for this document.
    fn available_for(self, config: &AppConfig, path: &Path) -> bool {
        match self {
            Self::MicrosoftOffice => app_installed(path),
            // Asked of the configuration already in hand, never of the lock behind it: this
            // walk runs under that lock (`page_engine`), and `available` would take it again
            // on the same thread — a deadlock reached only once the walk gets past an engine
            // that is not here, which is what uninstalling the chosen one did.
            Self::LibreOffice => crate::engines::libreoffice_render::available_in(config),
            Self::OnlyOffice | Self::WordCraft | Self::GridCraft | Self::DeckCraft => {
                crate::engines::cli_office_render::available_in(config, self)
            }
            Self::ArtCraft => match artcraft_member(path) {
                Some(member) => member.available_for(config, path),
                None => false,
            },
        }
    }

    /// Whether this engine is installed on this machine under `config`, no document asked.
    ///
    /// [`available_for`](Self::available_for) asks it of one document — Microsoft Office
    /// there is the one application that owns the document's family — and this asks it of
    /// the choice itself, for the two places that have no document: a start (or a reload)
    /// putting a choice naming a missing engine back to one that is here (see
    /// [`reset_unavailable_choices`]), and the tray row for the engine being greyed where
    /// there is nothing to choose. Microsoft Office there is any of the three applications
    /// (see [`any_app_installed`]).
    ///
    /// Asked of the configuration in hand and never of the lock behind it, for the reason
    /// `available_for` gives: a reload runs under that lock.
    pub fn installed_in(self, config: &AppConfig) -> bool {
        match self {
            Self::MicrosoftOffice => any_app_installed(),
            Self::LibreOffice => crate::engines::libreoffice_render::available_in(config),
            Self::OnlyOffice | Self::WordCraft | Self::GridCraft | Self::DeckCraft => {
                crate::engines::cli_office_render::available_in(config, self)
            }
            // The trio as one choice is here where any of its three programs is.
            Self::ArtCraft => {
                Self::WordCraft.installed_in(config)
                    || Self::GridCraft.installed_in(config)
                    || Self::DeckCraft.installed_in(config)
            }
        }
    }

    /// Whether this engine is installed on this machine here and now.
    pub fn installed(self) -> bool {
        CONFIG
            .lock()
            .ok()
            .is_some_and(|config| self.installed_in(&config))
    }
}

/// Put the Office choices back to engines this machine has, in `config`.
///
/// A choice naming an engine that is not here — WordCraft set as the engine and then
/// uninstalled is the case that asked for this — is answered with the first engine that is
/// here, in the order `Best` prefers them (Microsoft Office, LibreOffice, ONLYOFFICE,
/// ArtCraft), and with the default where none is: a choice has to name something, and the
/// default is the row the tray greys where even it is not here. A named fallback naming a
/// missing engine goes back to `Best`, which is the walk of what is here.
///
/// Asked at a start and at every reload of `config.ini`, the way the video choice is put
/// back to `Best` there (see `VideoEngine::installed`), so the setting itself — not only
/// the walk that skips a missing engine per document — stops naming a program that is not
/// on the machine. At a start the put-right value is what the file is written back with;
/// a reload writes nothing, as every repair a reload makes writes nothing.
///
/// It asks only of the configuration handed in — registry reads and `is_file` checks, no
/// lock of its own — because a reload runs with the configuration's lock held.
pub(crate) fn reset_unavailable_choices(config: &mut AppConfig) {
    // A choice naming WordCraft alone is the trio choice now: WordCraft keeps working as
    // the member a word-processing document is asked of, and the tray's one ArtCraft row
    // is where the choice is made and shown.
    if config.office_engine == OfficeEngine::WordCraft {
        config.office_engine = OfficeEngine::ArtCraft;
    }

    let chosen = config.office_engine;
    if !chosen.installed_in(config) {
        config.office_engine = [
            OfficeEngine::MicrosoftOffice,
            OfficeEngine::LibreOffice,
            OfficeEngine::OnlyOffice,
            OfficeEngine::ArtCraft,
        ]
        .iter()
        .copied()
        .find(|engine| engine.installed_in(config))
        .unwrap_or(DEFAULT_OFFICE_ENGINE);
    }

    if let Some(engine) = config.office_fallback.engine() {
        if !engine.installed_in(config) {
            config.office_fallback = OfficeFallback::Best;
        }
    }
}

/// The engines tried for one document, in order: the chosen one, then the fallback's.
///
/// `Best` is the app's own order of preference, and every engine in it is a candidate the
/// availability check below may then skip. A named fallback is that one engine and nothing
/// else. The chosen engine is never listed twice.
fn engine_chain(engine: OfficeEngine, fallback: OfficeFallback) -> Vec<OfficeEngine> {
    let mut chain = vec![engine];

    match fallback {
        OfficeFallback::Best => chain.extend([
            OfficeEngine::MicrosoftOffice,
            OfficeEngine::LibreOffice,
            OfficeEngine::OnlyOffice,
            OfficeEngine::WordCraft,
            OfficeEngine::GridCraft,
            OfficeEngine::DeckCraft,
        ]),
        named => {
            if let Some(candidate) = named.engine() {
                chain.push(candidate);
            }
        }
    }

    chain.iter().fold(Vec::new(), |mut unique, engine| {
        if !unique.contains(engine) {
            unique.push(*engine);
        }
        unique
    })
}

/// The ArtCraft trio member for a document's family: its word processor for a Word
/// document, its spreadsheet for a workbook, its presentation app for a deck, and nothing
/// for a name no family claims. The choice `ArtCraft` is expanded to this member wherever
/// a document is asked of it (see `for_document`).
fn artcraft_member(path: &Path) -> Option<OfficeEngine> {
    match app_for(path) {
        Some(OfficeApp::Word) => Some(OfficeEngine::WordCraft),
        Some(OfficeApp::Excel) => Some(OfficeEngine::GridCraft),
        Some(OfficeApp::PowerPoint) => Some(OfficeEngine::DeckCraft),
        None => None,
    }
}

/// The Office names ONLYOFFICE's Document Builder reads, as its own supported-formats table
/// lists them: the word-processing, spreadsheet and presentation families it converts, and no
/// others. A name it does not read is left to the engine behind it rather than converted into a
/// refusal.
fn onlyoffice_reads(path: &Path) -> bool {
    let Some(extension) = path.extension().and_then(|extension| extension.to_str()) else {
        return false;
    };

    matches!(
        extension.to_ascii_lowercase().as_str(),
        "doc"
            | "docx"
            | "dot"
            | "dotx"
            | "odt"
            | "ott"
            | "rtf"
            | "txt"
            | "html"
            | "htm"
            | "xls"
            | "xlsx"
            | "ods"
            | "ots"
            | "csv"
            | "xltx"
            | "ppt"
            | "pptx"
            | "ppsx"
            | "potx"
            | "odp"
            | "otp"
    )
}

/// Which engine this document's page is asked of here and now: the tray's
/// `Engine → Select Engine → Office` choice and the machine it is made on, read
/// together.
///
/// It is one question with one answer, asked by every side that needs one — the request side
/// before it asks an engine for a page, the side that reads a page back, and the render
/// engine's own `imports` — so that a page one side asks for is a page the other side draws,
/// and a document is never drawn by both engines at once. What a caller does with an answer
/// it does not like is nothing: where the render engine is the engine, a page it has not
/// drawn yet is the wait a hover is in, not a reason to ask the application as well.
///
/// **The choice is the one the document on screen was drawn by, not the tray's of now** (see
/// `engines_in_effect`): a row moved while a document is up is one the next document is
/// drawn by, and asking the engine that has just been left behind for a page the engine now
/// chosen has already drawn is a page nobody can read — the page in hand is keyed by the
/// engine that drew it (see `document_cache`).
pub fn page_engine(path: &Path) -> Option<OfficeEngine> {
    let engine = crate::config::config::office_engine_in_effect();
    let fallback = crate::config::config::office_fallback_in_effect();

    CONFIG
        .lock()
        .ok()
        .and_then(|config| OfficeEngine::for_document(&config, engine, fallback, path))
}

/// The box a document's page is measured by when nothing else can measure it, by
/// the shape that family's pages have: a Word page is a portrait sheet, a workbook's
/// first printed page is usually a landscape one, and a slide is a slide.
///
/// What a render is asked for is the room the preview may take rather than this, so
/// that a slide is exported at the width the display can show (see
/// `preview_window::request_office_render`). This is the answer for a document whose
/// page cannot be read — a file whose export was cut short, say — where a page-shaped
/// box still says more than a spinner's own.
pub fn default_page_size(path: &Path) -> (u32, u32) {
    match app_for(path) {
        Some(OfficeApp::Excel) => (1123, 794),
        Some(OfficeApp::PowerPoint) => (1280, 720),
        Some(OfficeApp::Word) | None => (794, 1123),
    }
}

/// The container the file's own header reports, or `None` for a file that is
/// neither — a text file wearing a document's name, say.
///
/// The render tier asks this before a path is handed to Office: what a document is
/// called is the hover gate's question and what it *is* is the engine's, but a file
/// that is not a document at all is not worth an Office start.
pub fn container_kind(path: &Path) -> Option<OfficeContainer> {
    let mut file = File::open(path).ok()?;
    let mut probe = [0u8; CONTAINER_PROBE_BYTES];
    let read = file.read(&mut probe).ok()?;

    if read >= OOXML_MAGIC.len() && probe[..OOXML_MAGIC.len()] == OOXML_MAGIC {
        return Some(OfficeContainer::Ooxml);
    }
    if read >= OLE_MAGIC.len() && probe == OLE_MAGIC {
        return Some(OfficeContainer::Ole);
    }

    None
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::PathBuf;

    #[test]
    fn finds_an_engine_by_family() {
        assert_eq!(
            app_for(&PathBuf::from(r"C:\docs\report.docx")),
            Some(OfficeApp::Word)
        );
        assert_eq!(
            app_for(&PathBuf::from(r"C:\docs\legacy.doc")),
            Some(OfficeApp::Word)
        );
        assert_eq!(
            app_for(&PathBuf::from(r"C:\docs\book.xlsb")),
            Some(OfficeApp::Excel)
        );
        assert_eq!(
            app_for(&PathBuf::from(r"C:\docs\deck.pptx")),
            Some(OfficeApp::PowerPoint)
        );
        assert_eq!(app_for(&PathBuf::from(r"C:\docs\notes.txt")), None);
    }

    #[test]
    fn reads_the_container_from_the_file_itself() {
        // A folder of this module's own: the tests run beside each other, and one
        // of them clearing its fixtures must not take another's with it.
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-office-tests")
            .join("containers");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let ooxml = folder.join("probe-ooxml.bin");
        std::fs::write(&ooxml, [b'P', b'K', 0x03, 0x04, 0, 0, 0, 0]).expect("a written probe");
        let ole = folder.join("probe-ole.bin");
        std::fs::write(&ole, OLE_MAGIC).expect("a written probe");
        let other = folder.join("probe-other.bin");
        std::fs::write(&other, b"not a document at all").expect("a written probe");

        assert_eq!(container_kind(&ooxml), Some(OfficeContainer::Ooxml));
        assert_eq!(container_kind(&ole), Some(OfficeContainer::Ole));
        assert_eq!(container_kind(&other), None);
        assert_eq!(container_kind(Path::new("Z:\\does\\not\\exist.docx")), None);

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// Which engine a document is asked of is the setting's answer first and the machine's
    /// second: the render engine where the tray has chosen it and it is installed to be
    /// asked, and otherwise the application that owns the format where it is here, with the
    /// render engine as the fallback for a family this machine has no application for.
    ///
    /// The machine's own answers are what the expectations are written from — whether an
    /// application or the render engine is installed is not something a test can decide — but
    /// the rule is one of this app's, and it is what this asserts. The configuration and the
    /// choice are both built here rather than taken from the app's own, so that what a
    /// developer's `config.ini` holds cannot decide what this test expects.
    #[test]
    fn asks_the_engine_the_setting_names_where_it_is_installed() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-office-tests")
            .join("engine-choice");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let document = folder.join("report.docx");
        std::fs::write(&document, b"PK\x03\x04\x00\x00\x00\x00").expect("a written document");

        let machine_says = if app_installed(&document) {
            OfficeEngine::MicrosoftOffice
        } else {
            OfficeEngine::LibreOffice
        };
        let engine_installed = crate::engines::libreoffice_render::available();

        let started_at = AppConfig::default();

        assert_eq!(
            OfficeEngine::for_document(
                &started_at,
                started_at.office_engine,
                started_at.office_fallback,
                &document
            ),
            Some(machine_says),
            "the setting the app starts at asks the application, and the render engine only \
             where the application that owns the format is not here"
        );

        let chosen = AppConfig {
            office_engine: OfficeEngine::LibreOffice,
            ..AppConfig::default()
        };

        assert_eq!(
            OfficeEngine::for_document(
                &chosen,
                chosen.office_engine,
                chosen.office_fallback,
                &document
            ),
            Some(if engine_installed {
                OfficeEngine::LibreOffice
            } else {
                machine_says
            }),
            "and the render engine is asked for every Office document where the setting names \
             it — or the machine's own answer where there is no engine installed to ask, which \
             is a preview rather than a wait for one that will never come"
        );

        let unclaimed = folder.join("report.bin");
        std::fs::write(&unclaimed, b"PK\x03\x04\x00\x00\x00\x00").expect("a written file");

        assert_eq!(
            OfficeEngine::for_document(
                &chosen,
                chosen.office_engine,
                chosen.office_fallback,
                &unclaimed
            ),
            None,
            "while a name the Office list does not claim is nobody's to draw, whichever engine \
             the setting names"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// The ArtCraft choice asks the trio member for the document's family, and never the
    /// choice itself: a page is keyed by the member that drew it. Each answer is written
    /// from this machine's own installations, like the choice test above.
    #[test]
    fn the_artcraft_choice_asks_the_member_for_the_family() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-office-tests")
            .join("artcraft-choice");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let cases = [
            ("report.docx", OfficeEngine::WordCraft),
            ("book.xlsx", OfficeEngine::GridCraft),
            ("slides.pptx", OfficeEngine::DeckCraft),
        ];

        for (name, member) in cases {
            let document = folder.join(name);
            std::fs::write(&document, b"PK\x03\x04\x00\x00\x00\x00").expect("a written document");

            let asked = OfficeEngine::for_document(
                &AppConfig::default(),
                OfficeEngine::ArtCraft,
                OfficeFallback::Best,
                &document,
            );

            assert_ne!(
                asked,
                Some(OfficeEngine::ArtCraft),
                "{name} is never asked of the choice itself"
            );

            if crate::engines::cli_office_render::available(member) {
                assert_eq!(
                    asked,
                    Some(member),
                    "and {name} is asked of its family's member where that program is here"
                );
            }
        }

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// The ArtCraft fallback asks the trio member for the document's family, behind
    /// whatever engine stands first: a workbook whose own application is not here falls
    /// back to GridCraft and a deck to DeckCraft, where the WordCraft-only fallback this
    /// replaced asked nothing of either family at all. Each answer is written from this
    /// machine's own installations, like the choice test above.
    #[test]
    fn the_artcraft_fallback_asks_the_member_for_the_family() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-office-tests")
            .join("artcraft-fallback");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let cases = [
            ("report.docx", OfficeEngine::WordCraft),
            ("book.xlsx", OfficeEngine::GridCraft),
            ("slides.pptx", OfficeEngine::DeckCraft),
        ];

        for (name, member) in cases {
            let document = folder.join(name);
            std::fs::write(&document, b"PK\x03\x04\x00\x00\x00\x00").expect("a written document");

            let asked = OfficeEngine::for_document(
                &AppConfig::default(),
                OfficeEngine::MicrosoftOffice,
                OfficeFallback::ArtCraft,
                &document,
            );

            assert_ne!(
                asked,
                Some(OfficeEngine::ArtCraft),
                "{name} is never asked of the fallback choice itself"
            );

            if crate::engines::cli_office_render::available(member) && !app_installed(&document) {
                assert_eq!(
                    asked,
                    Some(member),
                    "and {name} falls back to its family's member where that program is here \
                     and the application that owns the format is not"
                );
            }
        }

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// Asking which engine draws a document while the configuration's lock is already held —
    /// the way [`page_engine`] asks it — answers rather than deadlocking on that lock.
    ///
    /// The chain is walked under the lock, and an engine whose availability is asked by
    /// reading the configuration again (`libreoffice_render::available`, against the
    /// `available_in` the command-line engines answer with) takes a lock its caller already
    /// holds: a non-reentrant mutex, so the thread stops there for good, holding the lock
    /// every other question of the configuration waits on behind it. WordCraft installed
    /// hid it — the chain stopped at the first engine asked — and uninstalling it (or
    /// naming LibreOffice outright) is what put the walk on the engine behind it.
    ///
    /// The ask runs on a thread of its own under a timeout so a deadlock is a failed test
    /// rather than a test binary stopped for good.
    #[test]
    fn asking_for_an_engine_under_the_held_lock_answers_rather_than_deadlocks() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-office-tests")
            .join("held-lock");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let document = folder.join("report.docx");
        std::fs::write(&document, b"PK\x03\x04\x00\x00\x00\x00").expect("a written document");

        // LibreOffice named outright: the first engine in the chain is the one whose
        // availability used to be read back through the lock, on any machine.
        let config = AppConfig::default();
        let expected = OfficeEngine::for_document(
            &config,
            OfficeEngine::LibreOffice,
            OfficeFallback::LibreOffice,
            &document,
        );

        // The choice being put right under the same held lock, which is where a reload puts
        // it: WordCraft named as the choice and ArtCraft as the fallback, as a machine that
        // uninstalled it holds them.
        let mut expected_reset = AppConfig {
            office_engine: OfficeEngine::WordCraft,
            office_fallback: OfficeFallback::ArtCraft,
            ..AppConfig::default()
        };
        reset_unavailable_choices(&mut expected_reset);

        let _held = CONFIG
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        let (asked, answer) = std::sync::mpsc::channel();
        let config = config.clone();
        let document = document.clone();
        std::thread::spawn(move || {
            let mut reset = AppConfig {
                office_engine: OfficeEngine::WordCraft,
                office_fallback: OfficeFallback::ArtCraft,
                ..config.clone()
            };
            reset_unavailable_choices(&mut reset);
            let _ = asked.send((
                OfficeEngine::for_document(
                    &config,
                    OfficeEngine::LibreOffice,
                    OfficeFallback::LibreOffice,
                    &document,
                ),
                reset.office_engine,
                reset.office_fallback,
            ));
        });

        let (answer, reset_engine, reset_fallback) = answer
            .recv_timeout(std::time::Duration::from_secs(10))
            .expect(
                "the engine question answers under the held lock, rather than deadlocking on it",
            );
        assert_eq!(
            answer, expected,
            "and it answers what the same question answers unlocked"
        );
        assert_eq!(
            (reset_engine, reset_fallback),
            (expected_reset.office_engine, expected_reset.office_fallback),
            "and the choices are put right under the held lock too, as a reload puts them"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }

    /// A choice naming an engine this machine has not got is put back to one it has, and a
    /// choice naming one it has is left where it is.
    ///
    /// The expectations are written from this machine's own answers — which engines are
    /// installed here is not something a test can decide — but the rule is one of this app's,
    /// and it is what this asserts: the first engine in `Best`'s order that is installed, or
    /// the default where none is, and `Best` for a fallback naming a missing engine.
    #[test]
    fn a_choice_naming_a_missing_engine_is_put_back_to_one_that_is_here() {
        fn named(engine: OfficeEngine) -> OfficeFallback {
            match engine {
                OfficeEngine::MicrosoftOffice => OfficeFallback::MicrosoftOffice,
                OfficeEngine::LibreOffice => OfficeFallback::LibreOffice,
                OfficeEngine::OnlyOffice => OfficeFallback::OnlyOffice,
                OfficeEngine::WordCraft
                | OfficeEngine::GridCraft
                | OfficeEngine::DeckCraft
                | OfficeEngine::ArtCraft => OfficeFallback::ArtCraft,
            }
        }

        let engines = [
            OfficeEngine::MicrosoftOffice,
            OfficeEngine::LibreOffice,
            OfficeEngine::OnlyOffice,
            OfficeEngine::ArtCraft,
            OfficeEngine::GridCraft,
            OfficeEngine::DeckCraft,
        ];
        // The order a missing choice is put back by (see `reset_unavailable_choices`):
        // the trio there is the one choice, however many of its programs are here.
        let preferred = [
            OfficeEngine::MicrosoftOffice,
            OfficeEngine::LibreOffice,
            OfficeEngine::OnlyOffice,
            OfficeEngine::ArtCraft,
        ];
        let first_present = preferred
            .iter()
            .copied()
            .find(|engine| engine.installed_in(&AppConfig::default()))
            .unwrap_or(DEFAULT_OFFICE_ENGINE);

        for engine in engines {
            let present = engine.installed_in(&AppConfig::default());
            let mut config = AppConfig {
                office_engine: engine,
                office_fallback: named(engine),
                ..AppConfig::default()
            };

            reset_unavailable_choices(&mut config);

            assert_eq!(
                config.office_engine,
                if present { engine } else { first_present },
                "the choice names the engine chosen where it is here, and the first that is \
                 here where it is not"
            );
            assert_eq!(
                config.office_fallback,
                if named(engine).engine().is_some_and(|fallback_engine| {
                    fallback_engine.installed_in(&AppConfig::default())
                }) {
                    named(engine)
                } else {
                    OfficeFallback::Best
                },
                "and the fallback naming it does the same, back to `Best` where it is not here"
            );
        }
    }

    /// The chain is the choice first, then the fallback's engines, with no engine asked twice.
    #[test]
    fn the_chain_is_the_choice_then_the_fallback() {
        assert_eq!(
            engine_chain(OfficeEngine::OnlyOffice, OfficeFallback::Best),
            vec![
                OfficeEngine::OnlyOffice,
                OfficeEngine::MicrosoftOffice,
                OfficeEngine::LibreOffice,
                OfficeEngine::WordCraft,
                OfficeEngine::GridCraft,
                OfficeEngine::DeckCraft,
            ],
            "Best is the app's own order, with the engine already at the front left out"
        );

        assert_eq!(
            engine_chain(OfficeEngine::MicrosoftOffice, OfficeFallback::LibreOffice),
            vec![OfficeEngine::MicrosoftOffice, OfficeEngine::LibreOffice],
            "a named fallback is that one engine"
        );

        assert_eq!(
            engine_chain(OfficeEngine::MicrosoftOffice, OfficeFallback::ArtCraft),
            vec![OfficeEngine::MicrosoftOffice, OfficeEngine::ArtCraft],
            "a named ArtCraft fallback is the trio as one candidate, expanded to the member \
             for the document's family where the chain is walked (see `for_document`)"
        );

        assert_eq!(
            engine_chain(OfficeEngine::ArtCraft, OfficeFallback::ArtCraft),
            vec![OfficeEngine::ArtCraft],
            "an engine is never listed twice"
        );
    }

    /// An engine is asked only about the formats its importer reads: WordCraft is a word
    /// processor, ONLYOFFICE converts the three Office families, and LibreOffice reads the
    /// whole list.
    #[test]
    fn an_engine_is_asked_about_the_formats_it_reads() {
        assert!(OfficeEngine::WordCraft.reads(Path::new("report.docx")));
        assert!(OfficeEngine::WordCraft.reads(Path::new("letter.doc")));
        assert!(!OfficeEngine::WordCraft.reads(Path::new("book.xlsx")));

        assert!(OfficeEngine::GridCraft.reads(Path::new("book.xlsx")));
        assert!(OfficeEngine::GridCraft.reads(Path::new("book.xls")));
        assert!(!OfficeEngine::GridCraft.reads(Path::new("report.docx")));
        assert!(!OfficeEngine::GridCraft.reads(Path::new("slides.pptx")));

        assert!(OfficeEngine::DeckCraft.reads(Path::new("slides.pptx")));
        assert!(!OfficeEngine::DeckCraft.reads(Path::new("book.xlsx")));
        assert!(!OfficeEngine::DeckCraft.reads(Path::new("report.docx")));

        assert!(OfficeEngine::OnlyOffice.reads(Path::new("book.xlsx")));
        assert!(OfficeEngine::OnlyOffice.reads(Path::new("report.docx")));

        assert!(OfficeEngine::LibreOffice.reads(Path::new("anything.bin")));

        assert!(OfficeEngine::MicrosoftOffice.reads(Path::new("report.docx")));
        assert!(!OfficeEngine::MicrosoftOffice.reads(Path::new("notes.txt")));
    }
}
