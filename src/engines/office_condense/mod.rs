//! A small first-pages copy of an Office document for a hover preview.
//!
//! Opening a large Office file usually costs more than drawing its first page: the engines
//! this app hands a document to read and lay out the whole package, including media that
//! sits on pages nobody is looking at. A hover shows one page, so this module builds a
//! small synthetic document — the first few pages of the original, cut at a safe boundary —
//! and the configured engine renders that instead. The engine still does the layout and
//! styling, so the page keeps the engine's fidelity; what it no longer pays for is the rest
//! of the file.
//!
//! What is here is in-process and only reads the parts it needs: OOXML packages are copied
//! member by member out of their zip directory, and a legacy Word 97-2003 file is read
//! through a small OLE compound-file reader that fetches only the streams and ranges the
//! first pages use. Nothing here is a preview reader, and the original file is never
//! modified: the synthetic document is written into the engine's own stage folder and
//! deleted after the conversion.
//!
//! Condensing is for a hover's first page only. A pin or a Full Mode request that asks an
//! engine for the whole document keeps using the original source unchanged, and every
//! failure in here is answered with `None` so the caller falls back to that original. The
//! engine callers keep a hover on its ranged first page for every family handled here, even
//! where a pin starts in Full Mode, so condensing is never bypassed by the one-conversion
//! whole-document hover; the pin commissions the whole document separately on take-up.

mod excel;
mod legacy_doc;
mod ole;
mod opc;
mod powerpoint;
mod word;

use crate::formats::office_formats::{app_for, container_kind, OfficeApp, OfficeContainer};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU32, Ordering};

/// The Office families a condensed hover document can be built for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Family {
    Word,
    Excel,
    PowerPoint,
}

impl Family {
    /// The canonical OOXML extension the synthetic document is written with, whatever the
    /// source's own extension was (`.doc`, `.docm`, `.dotx`, ... are all one family).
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

/// The Office family a file's name belongs to, or `None` for a name no Office engine
/// claims. It is the same family answer the render tier uses, asked here without a
/// configuration or an engine check.
pub(crate) fn family_of(path: &Path) -> Option<Family> {
    app_for(path).map(Family::from_app)
}

/// Build a small first-pages copy of `source` for a hover preview in `stage_dir`.
///
/// The returned path is a synthetic document with the family's canonical extension
/// (`.docx`, `.xlsx`, `.pptx`), written under `stage_dir`. `None` means no condensed copy
/// could be made — an unsupported format, a malformed or encrypted package, an unsupported
/// structure, a format whose large size is not made smaller, or an allocation past the
/// budget — and the caller must use `source` itself. The original `source` is only read.
pub(crate) fn prepare_for_hover(
    source: &Path,
    family: Family,
    stage_dir: &Path,
) -> Option<PathBuf> {
    let container = container_kind(source)?;

    // A legacy `.xls` or `.ppt` is not read in process; its engine keeps using the original.
    // The same is true of an OOXML variant whose parts this module does not understand.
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

/// Build a condensed copy only for a request that asks for a page rather than the whole
/// document. A pin or Full Mode request for the whole artifact — or an engine like ONLYOFFICE
/// whose one conversion is both the hover page and the whole document — must never be handed
/// a synthetic file, because the artifact it keeps is opened as the whole document later.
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

/// A path of this conversion's own under `stage_dir`: a name nothing else reads until it
/// holds the complete synthetic document, and one that cannot collide with a conversion
/// whose stage folder happens to be the same.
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
