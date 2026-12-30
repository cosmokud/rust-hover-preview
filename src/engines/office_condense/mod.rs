//! Small first-pages copy of an Office document for a hover preview.
//!
//! Engines read and lay out the whole package (including media on unseen pages) while a hover
//! shows one page, so `prepare_for_hover` builds a synthetic document with only the early
//! content and the configured engine renders that instead; the engine keeps its own layout and
//! styling fidelity. In-process, read-only on the original; the synthetic file is written into
//! the caller's stage folder (engine workspace `stage/`, or `document_cache::temp_folder()` for
//! Microsoft Office) and deleted after conversion (`TempFileGuard`/stage cleanup).
//!
//! Per family: OOXML zip packages are rewritten part by part (`opc::Package` + `word::prune_docx`
//! / `powerpoint::prune_pptx` / `excel::prune_xlsx`); legacy Word 97-2003 `.doc` is converted
//! through the minimal OLE reader (`ole::CompoundFile` + `legacy_doc::to_minimal_docx`). Nothing
//! here is a preview reader.
//!
//! CONTRACT: hover first page only. Whole-document requests (pin / Full Mode) and non-ranged
//! engines get the original: ONLYOFFICE's one conversion is both hover page and whole document
//! (`src/engines/cli_office_render.rs::convert` passes `whole || !ranges_hover(engine)`, and
//! Microsoft Office's whole export `src/engines/office_render/worker.rs::render_whole_request`
//! never condenses). Every failure here returns `None` so the caller falls back to the original.
//! Engine callers keep a hover on its ranged first page for every family handled here even
//! where a pin starts in Full Mode (`src/engines/libreoffice_render.rs::hover_asks_whole_for`
//! and `src/engines/cli_office_render.rs::hover_asks_whole_for` both exclude
//! `family_of(path).is_some()`), so condensing is never bypassed by the one-conversion
//! whole-document hover; the pin commissions the whole document on take-up.

mod excel;
mod legacy_doc;
mod ole;
mod opc;
mod powerpoint;
mod word;

use crate::formats::office_formats::{app_for, container_kind, OfficeApp, OfficeContainer};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU32, Ordering};

/// Office families `office_condense` covers (Word, Excel, PowerPoint).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Family {
    Word,
    Excel,
    PowerPoint,
}

impl Family {
    /// Canonical OOXML output extension for `Family` (`docx`/`xlsx`/`pptx`) regardless of the
    /// source extension (`.doc`, `.docm`, `.dotx`, ... are all Word family; legacy `.doc` is
    /// also written as `.docx`).
    pub(crate) fn extension(self) -> &'static str {
        match self {
            Self::Word => "docx",
            Self::Excel => "xlsx",
            Self::PowerPoint => "pptx",
        }
    }

    fn from_app(app: OfficeApp) -> Self {
        match app {
            OfficeApp::Word => Self::Word,
            OfficeApp::Excel => Self::Excel,
            OfficeApp::PowerPoint => Self::PowerPoint,
        }
    }
}

/// Office family from `source`'s extension (`OfficeApp` -> `Family`) via
/// `src/formats/office_formats.rs::app_for`; `None` for a name no Office family claims (e.g.
/// `.cdr`, `.odt`). Same family answer the render tier uses, without config or engine checks.
pub(crate) fn family_of(path: &Path) -> Option<Family> {
    app_for(path).map(Family::from_app)
}

/// Build a small first-pages copy of `source` for a hover preview, in `stage_dir`.
///
/// CONTRACT: returns the synthetic file's path (`condensed_path`, canonical family extension)
/// only when written; `source` is only read. `None` = no copy could be made and the caller
/// must use `source` itself: `container_kind` rejects missing/non-Office-magic files, legacy
/// OLE is accepted only for `Family::Word`, and the family pruner fails on malformed, encrypted
/// or unsupported structure, a part over `XML_PART_CAP`, or total uncompressed bytes over
/// `opc::package_budget()`. On failure the partial target file is removed.
pub(crate) fn prepare_for_hover(
    source: &Path,
    family: Family,
    stage_dir: &Path,
) -> Option<PathBuf> {
    let container = container_kind(source)?;

    // Only legacy Word `.doc` has an in-process OLE reader (`legacy_doc::to_minimal_docx`);
    // legacy `.xls`/`.ppt` (OLE, non-Word) return `None` so the engine keeps the original.
    // OOXML variants/unrecognized structures fail to `None` in the family pruners below.
    if container == OfficeContainer::Ole && family != Family::Word {
        return None;
    }

    std::fs::create_dir_all(stage_dir).ok()?;
    let target = condensed_path(stage_dir, family)?;

    let written = match container {
        OfficeContainer::Ooxml => match family {
            Family::Word => word::prune_docx(source, &target),
            Family::PowerPoint => powerpoint::prune_pptx(source, &target),
            Family::Excel => excel::prune_xlsx(source, &target),
        },
        OfficeContainer::Ole => legacy_doc::to_minimal_docx(source, &target),
    };

    if written {
        Some(target)
    } else {
        let _ = std::fs::remove_file(&target);
        None
    }
}

/// `prepare_for_hover` only when `whole` is false; a `whole` request returns `None`.
///
/// Callers pass `whole` (`src/engines/libreoffice_render.rs::convert`) or `whole ||
/// !ranges_hover(engine)` (`src/engines/cli_office_render.rs::convert`), so ONLYOFFICE (one
/// conversion = hover page + whole document) and full-mode pins never get a synthetic file
/// that would later be opened as the whole document. Microsoft Office's worker calls
/// `prepare_for_hover` directly for hover requests only; its whole export
/// (`src/engines/office_render/worker.rs::render_whole_request`) never condenses.
pub(crate) fn prepare_for_request(
    source: &Path,
    family: Family,
    stage_dir: &Path,
    whole: bool,
) -> Option<PathBuf> {
    if whole {
        return None;
    }
    prepare_for_hover(source, family, stage_dir)
}

/// Unique target path under `stage_dir`: `condensed-<pid>-<counter>.<family extension>`
/// (`COUNTER` is a process-wide `AtomicU32`). Uniqueness matters when conversions share a
/// stage folder (Microsoft Office passes `document_cache::temp_folder()`). The caller hands
/// the path to the engine only after `prepare_for_hover` has written it whole.
fn condensed_path(stage_dir: &Path, family: Family) -> Option<PathBuf> {
    static COUNTER: AtomicU32 = AtomicU32::new(0);

    let folder = stage_dir;
    std::fs::create_dir_all(folder).ok()?;
    Some(folder.join(format!(
        "condensed-{}-{}.{}",
        std::process::id(),
        COUNTER.fetch_add(1, Ordering::Relaxed),
        family.extension()
    )))
}

#[cfg(test)]
mod tests;
