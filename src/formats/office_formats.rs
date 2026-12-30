//! Office document families and page-engine resolution: family/ProgID mapping (`OfficeApp`,
//! `app_for`), container probing (`container_kind`), and which engine draws a document's page
//! (`OfficeEngine::for_document`, `page_engine`).
//!
//! XREF: `[office]` row `src/formats/lists/list_store.rs::OFFICE` (defaults
//! `src/formats/lists/built_ins.rs::DEFAULT_OFFICE_EXTENSIONS`; `before: &[]`, `repaired: false`).

use crate::config::config::{AppConfig, OfficeEngine, OfficeFallback, DEFAULT_OFFICE_ENGINE};
use crate::CONFIG;
use std::fs::File;
use std::io::Read;
use std::path::Path;

/// Container probe length in bytes and the two header signatures `container_kind` compares.
/// UNIT: `OOXML_MAGIC` is the 4-byte zip local-file-header prefix (`PK\x03\x04`) compared
/// against the first 4 bytes read; `OLE_MAGIC` is the full 8-byte OLE compound-file signature.
const CONTAINER_PROBE_BYTES: usize = 8;
const OOXML_MAGIC: [u8; 4] = [b'P', b'K', 0x03, 0x04];
const OLE_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// Container layout reported by a document's own header (`container_kind`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeContainer {
    /// Zip package holding OOXML parts.
    Ooxml,
    /// OLE compound file: Word/Excel/PowerPoint 97-2003.
    Ole,
}

/// Owning Office application for a document family: COM render tier
/// (`src/engines/office_render`) and family-based install checks (`app_installed`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeApp {
    Word,
    Excel,
    PowerPoint,
}

impl OfficeApp {
    /// COM automation ProgID: `Object::create` activates it
    /// (`src/engines/office_render/com.rs::Object::create`);
    /// `src/formats/codecs.rs::prog_id_installed` registry-checks it via `CLSIDFromProgID`.
    pub fn prog_id(self) -> &'static str {
        match self {
            Self::Word => "Word.Application",
            Self::Excel => "Excel.Application",
            Self::PowerPoint => "PowerPoint.Application",
        }
    }

    /// Process image name (case-insensitive) used by `src/engines/office_render/engines.rs`
    /// (`Engine::create`, `end_owned_office`) to snapshot running processes, attribute only
    /// instances this app started, and end those without touching a user's already-open Office.
    pub fn image_name(self) -> &'static str {
        match self {
            Self::Word => "WINWORD.EXE",
            Self::Excel => "EXCEL.EXE",
            Self::PowerPoint => "POWERPNT.EXE",
        }
    }
}

/// Office application owning `path`'s family, matched by extension prefix: `doc`/`dot` -> Word,
/// `xls`/`xlt` -> Excel, `ppt`/`pps`/`pot` -> PowerPoint; `None` otherwise.
///
/// Prefix matching (not `[office]` list membership) means a user-added name such as `docx2`
/// still finds its engine. GOTCHA: reads `Path::extension()` directly, so a single-dot dotfile
/// (`.docx`) gives `None` here, unlike `src/formats/text_formats.rs::lookup_extension`; the
/// `OFFICE` list claim
/// plus `for_document` decide whether such a name is previewed at all.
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

/// Whether the Office application owning `path`'s family is registered on this machine.
///
/// CONTRACT: `app_for(path)` -> `src/formats/codecs.rs::prog_id_installed(prog_id)`
/// (`CLSIDFromProgID` registry read, no process started); `None` family -> false. Used by
/// `src/formats/routing/readers.rs::can_answer` (`Reader::Office`), `available_for`, and the
/// `for_document` final fallback;
/// `src/formats/libre_formats.rs::engine_page_kind` goes through `page_engine`.
pub fn app_installed(path: &Path) -> bool {
    app_for(path).is_some_and(|app| crate::formats::codecs::prog_id_installed(app.prog_id()))
}

/// Whether any of the three Office applications is registered on this machine.
///
/// Machine-wide counterpart of `app_installed` for callers with no document:
/// `OfficeEngine::installed_in(MicrosoftOffice)` (choice reset, tray row grey-out) treats
/// Microsoft Office as the three applications together — any one registered makes the choice
/// available.
pub(crate) fn any_app_installed() -> bool {
    [OfficeApp::Word, OfficeApp::Excel, OfficeApp::PowerPoint]
        .iter()
        .any(|app| crate::formats::codecs::prog_id_installed(app.prog_id()))
}

impl OfficeEngine {
    /// Engine asked for `path`'s page under `config`, `engine` and `fallback`; `None` when
    /// `config` excludes `path` or `[office]` does not claim it.
    ///
    /// ORDER: walk `engine_chain(engine, fallback)` (an `ArtCraft` candidate expands per
    /// document via `artcraft_member`); the first candidate where `reads(path)` and
    /// `available_for(config, path)` both hold wins.
    /// CONTRACT: a claimed, non-excluded name always gets `Some` — when the whole chain misses,
    /// returns `MicrosoftOffice` if `app_installed(path)` else `LibreOffice` unconditionally
    /// (even if LibreOffice is not installed).
    ///
    /// Takes `config`, `engine` and `fallback` rather than reading them so callers can ask under
    /// any configuration (`PreviewType::enabled_in` pattern) and the answer is timing-independent:
    /// `page_engine` passes the latched `office_engine_in_effect`/`office_fallback_in_effect`
    /// (`src/config/config/engines_in_effect.rs`); `src/formats/routing/readers.rs::can_answer`
    /// passes `config.office_engine`/`config.office_fallback` directly.
    pub fn for_document(
        config: &AppConfig,
        engine: OfficeEngine,
        fallback: OfficeFallback,
        path: &Path,
    ) -> Option<Self> {
        if config.excludes(path) || !crate::formats::lists::OFFICE.claims(path, config) {
            return None;
        }

        // ORDER: chosen engine first, then the fallback chain; a candidate is skipped when it
        // does not read this document's format or is not installed. A full miss falls through
        // to the unconditional MicrosoftOffice/LibreOffice fallback below.
        for candidate in engine_chain(engine, fallback) {
            // ArtCraft is a choice, never a converter or cache key: expand it to the trio member
            // for this document's family; a family no member claims is skipped.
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

    /// Whether this engine's importer reads `path`'s format at all (format question, not
    /// machine availability).
    ///
    /// `MicrosoftOffice` -> the Word/Excel/PowerPoint families (`app_for`); `LibreOffice` -> true;
    /// `OnlyOffice` -> `onlyoffice_reads`; `WordCraft`/`GridCraft`/`DeckCraft` -> their single
    /// family; `ArtCraft` -> true (never consulted per document: `for_document` expands it
    /// first).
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

    /// Whether this engine has an installation to ask for `path` under `config`.
    ///
    /// ORDER: may be called under the `CONFIG` lock (`page_engine`); every arm uses a
    /// non-locking check (`src/engines/libreoffice_render.rs::available_in`,
    /// `src/engines/cli_office_render.rs::available_in`, `app_installed`), never a locking
    /// `available()` or `program()` (would re-lock `CONFIG` on the same thread and deadlock; see
    /// `installed_in` and the held-lock test).
    fn available_for(self, config: &AppConfig, path: &Path) -> bool {
        match self {
            Self::MicrosoftOffice => app_installed(path),
            // `available_in(config)`, never `src/engines/libreoffice_render.rs::available()`: this
            // walk runs under `CONFIG` and a second lock on the same thread deadlocks.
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

    /// Whether this engine is installed under `config`, no document involved.
    ///
    /// `MicrosoftOffice` -> `any_app_installed()` (any of the three apps); `LibreOffice` ->
    /// `src/engines/libreoffice_render.rs::available_in`; CLI engines ->
    /// `src/engines/cli_office_render.rs::available_in`;
    /// `ArtCraft` -> any of `WordCraft`/`GridCraft`/`DeckCraft`.
    ///
    /// Used where there is no document: `reset_unavailable_choices` at `load` and every
    /// `reload_from_disk` (`src/config/config/settings_io.rs::reset_engine_choices`), and tray
    /// grey-out (`src/shell/tray/submenus.rs`). Never locks `CONFIG` (callers may hold it);
    /// compare `available_for`, which asks per document.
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

    /// Whether this engine is installed under the live configuration: locks `CONFIG` once
    /// (poisoned lock -> `false`). Callers holding `&AppConfig` must use `installed_in`.
    pub fn installed(self) -> bool {
        CONFIG
            .lock()
            .ok()
            .is_some_and(|config| self.installed_in(&config))
    }
}

/// Put Office choices naming engines this machine lacks back to installed ones, in `config`.
///
/// ORDER: a stored `WordCraft` engine choice is migrated to `ArtCraft` first (the trio choice);
/// then a chosen engine not `installed_in(config)` becomes the first installed of
/// `[MicrosoftOffice, LibreOffice, OnlyOffice, ArtCraft]` (`Best` order with the trio collapsed),
/// or `DEFAULT_OFFICE_ENGINE` (`MicrosoftOffice`) when none is; then a named fallback not
/// installed becomes `OfficeFallback::Best`.
///
/// Runs from `src/config/config/settings_io.rs::reset_engine_choices` on `load` and every
/// `reload_from_disk` (not per hover). `load` writes the corrected value back when `differs`
/// sees it; `reload_from_disk` writes nothing. Never locks `CONFIG` (reload holds it) — only
/// `installed_in`/registry/`is_file` checks. XREF:
/// `src/config/config/setting_types.rs::VideoEngine::installed_in` is the analogous video reset.
pub(crate) fn reset_unavailable_choices(config: &mut AppConfig) {
    // Migration: a stored WordCraft engine choice is the ArtCraft trio choice; WordCraft stays
    // the Word-family member `for_document` asks, and the tray exposes the trio as one ArtCraft
    // popup (`src/shell/tray/submenus.rs::append_artcraft_menu`).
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

/// Candidate engines in order: the chosen one, then the fallback's, deduped preserving first
/// occurrence.
///
/// `Best` appends `[MicrosoftOffice, LibreOffice, OnlyOffice, WordCraft, GridCraft, DeckCraft]`;
/// a named fallback appends only its `OfficeFallback::engine()` (`ArtCraft` included, expanded
/// later per document in `for_document`); the chosen engine is never listed twice.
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

/// ArtCraft trio member for `path`'s family: `WordCraft` for Word, `GridCraft` for Excel,
/// `DeckCraft` for PowerPoint, `None` for a name no family claims.
///
/// XREF: `for_document` (expands `ArtCraft` candidates), `available_for`, `installed_in`.
fn artcraft_member(path: &Path) -> Option<OfficeEngine> {
    match app_for(path) {
        Some(OfficeApp::Word) => Some(OfficeEngine::WordCraft),
        Some(OfficeApp::Excel) => Some(OfficeEngine::GridCraft),
        Some(OfficeApp::PowerPoint) => Some(OfficeEngine::DeckCraft),
        None => None,
    }
}

/// Whether ONLYOFFICE Document Builder's supported-formats table lists `path`'s extension: an
/// explicit allowlist of Word/Excel/PowerPoint core names and some templates, ODF spellings,
/// `rtf`, `txt`, `html`, `htm`, `csv` (not every family name, e.g. no `docm`/`xlsm`/`pptm`).
///
/// GOTCHA: compares lowercased `Path::extension()` directly (not `lookup_extension`), so a
/// single-dot dotfile gives `false`. A name not listed here is skipped in the chain rather
/// than turned into a refusal.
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

/// Engine that owns `path`'s page here and now: latched tray choice plus machine availability.
///
/// Reads `office_engine_in_effect`/`office_fallback_in_effect`
/// (`src/config/config/engines_in_effect.rs`), latched when a preview is built: a tray row moved
/// while a document is up applies to the next document, not the one on screen. Locks `CONFIG`
/// and calls `OfficeEngine::for_document` under it.
///
/// One question for every side so request and load agree and a document is never drawn by both
/// engines: request side `src/ui/preview_window/engine_render.rs::{office_render_is_due,
/// external_engine_for_kind}`, loader `src/readers/office_preview.rs::{engine_page, usable_page}`
/// and `src/ui/preview_window/load.rs::load_engine_page_for_office`, pin viewer
/// `src/engines/pdf_viewer.rs::{viewer_pdf_for, whole_conversion_engine_for}`, render-engine
/// classification `src/formats/libre_formats.rs::engine_page_kind`. A caller that dislikes the
/// answer must wait rather than ask the other engine; pages are keyed by the engine that drew
/// them (`src/engines/document_cache.rs::key`).
pub fn page_engine(path: &Path) -> Option<OfficeEngine> {
    let engine = crate::config::config::office_engine_in_effect();
    let fallback = crate::config::config::office_fallback_in_effect();

    CONFIG
        .lock()
        .ok()
        .and_then(|config| OfficeEngine::for_document(&config, engine, fallback, path))
}

/// Fallback page dimensions for `path`'s family when no rendered page can be measured:
/// Word/unknown `(794, 1123)` portrait A4 at 96 dpi, Excel `(1123, 794)` landscape,
/// PowerPoint `(1280, 720)`.
///
/// UNIT: pixels. Only a fallback: `src/ui/preview_window/load.rs::load_office_preview` uses it
/// when `src/readers/office_preview.rs::measure` has no page, and
/// `src/ui/preview_window/event_loop.rs` when `PendingLoad::room` is absent; a render is asked
/// for the display room instead
/// (`src/ui/preview_window/engine_render.rs::request_office_render`).
pub fn default_page_size(path: &Path) -> (u32, u32) {
    match app_for(path) {
        Some(OfficeApp::Excel) => (1123, 794),
        Some(OfficeApp::PowerPoint) => (1280, 720),
        Some(OfficeApp::Word) | None => (794, 1123),
    }
}

/// Container type from the file's own first bytes (`CONTAINER_PROBE_BYTES`), or `None` when
/// the header is neither zip-OOXML nor OLE.
///
/// ORDER: reads 8 bytes; OOXML matches the first 4 (`PK\x03\x04`), OLE compares all 8. Used by
/// the Office render tier before starting Office
/// (`src/engines/office_render/worker.rs::{render_request, render_whole_request}`) and by hover
/// condensing (`src/engines/office_condense/mod.rs::prepare_for_hover`) to refuse a non-document
/// wearing a document's name.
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
        // Own subfolder under the shared temp root: tests run in parallel and one test's
        // `remove_dir_all` must not take another's fixtures.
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

    /// Asserts `for_document` picks: default config (`MicrosoftOffice`, `Best`) ->
    /// `MicrosoftOffice` if `app_installed` else `LibreOffice`; `LibreOffice` chosen ->
    /// `LibreOffice` if `src/engines/libreoffice_render.rs::available()` else the default answer;
    /// an unclaimed name -> `None`.
    ///
    /// Machine-dependent expectations (`app_installed`,
    /// `src/engines/libreoffice_render.rs::available`) are computed at run time; config and
    /// choice are built locally so a developer's `config.ini` cannot decide them. GOTCHA: the
    /// default-answer assertion assumes no CLI-only engine is installed without an Office app or
    /// LibreOffice — `Best`'s walk would return that engine before the final fallback.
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

    /// `ArtCraft` as the chosen engine expands to the family member (`WordCraft`/`GridCraft`/
    /// `DeckCraft`) and never returns `Some(ArtCraft)`; when
    /// `src/engines/cli_office_render.rs::available(member)` holds, the member is the answer even
    /// if an Office app is installed. Machine-dependent, computed at run time.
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

    /// `ArtCraft` as the named fallback expands to the family member behind `MicrosoftOffice`:
    /// with the owning app absent and the member available the member is returned (never
    /// `Some(ArtCraft)`); with the app installed, `MicrosoftOffice` wins first. Machine-dependent
    /// expectations, computed at run time.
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

    /// `for_document` and `reset_unavailable_choices` answer while the caller already holds
    /// `CONFIG` (as `page_engine` and `reload_from_disk` do) instead of deadlocking on the
    /// non-reentrant mutex.
    ///
    /// Regression: `available_for`/`installed_in` must use the non-locking `*_in(config)` helpers
    /// (`src/engines/libreoffice_render.rs::available_in`,
    /// `src/engines/cli_office_render.rs::available_in`), never the locking `available()` or
    /// `program()`. With WordCraft installed the walk stopped at it and hid the bug;
    /// uninstalling it or naming LibreOffice put the walk on LibreOffice.
    ///
    /// Runs on a worker thread with a 10 s timeout so a deadlock fails the test rather than
    /// hanging the binary; the main thread holds `CONFIG` until the tuple arrives.
    #[test]
    fn asking_for_an_engine_under_the_held_lock_answers_rather_than_deadlocks() {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-office-tests")
            .join("held-lock");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let document = folder.join("report.docx");
        std::fs::write(&document, b"PK\x03\x04\x00\x00\x00\x00").expect("a written document");

        // LibreOffice chosen outright: first candidate whose availability previously re-locked
        // `CONFIG`, on any machine.
        let config = AppConfig::default();
        let expected = OfficeEngine::for_document(
            &config,
            OfficeEngine::LibreOffice,
            OfficeFallback::LibreOffice,
            &document,
        );

        // Expected reset computed unlocked: stored `WordCraft` engine choice + `ArtCraft`
        // fallback, as a machine that uninstalled WordCraft holds them.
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

    /// `reset_unavailable_choices`: an engine choice not `installed_in` becomes the first
    /// installed of `[MicrosoftOffice, LibreOffice, OnlyOffice, ArtCraft]` else
    /// `DEFAULT_OFFICE_ENGINE`; an installed choice stays; a named fallback not installed becomes
    /// `Best`.
    ///
    /// Expectations come from this machine's `installed_in`; `named()` maps the trio members to
    /// `OfficeFallback::ArtCraft`. GOTCHA: `WordCraft` is not in `engines` here because a stored
    /// `WordCraft` engine choice is migrated to `ArtCraft` before the availability check.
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
        // Mirrors `reset_unavailable_choices`'s preferred order: `Best` with the trio collapsed
        // to `ArtCraft`, however many of its programs are installed.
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

    /// `engine_chain`: chosen engine first, then `Best` order or the named fallback's engine,
    /// with no engine listed twice. `ArtCraft` stays unexpanded here (expanded in `for_document`).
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

    /// `reads`: `WordCraft` Word family only, `GridCraft` Excel only, `DeckCraft` PowerPoint only,
    /// `OnlyOffice` `onlyoffice_reads` names, `LibreOffice` any name, `MicrosoftOffice`
    /// Word/Excel/PowerPoint families (`app_for`).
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
