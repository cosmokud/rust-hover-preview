//! Shared file-name lookups (`lookup_extension`, `lookup_name`, `is_extensionless`,
//! `is_html_extension`) used by every list claim and format gate.
//!
//! The lists themselves — built-in entries, older shipped snapshots and the entry rules — are
//! rows of `src/formats/lists/list_store.rs::LISTS` (`crate::formats::lists`); this module keeps
//! only the non-list half: a name is read the same way for every kind, in two forms because a
//! file name is not always an extension.
//!
//! `lookup_extension`: lowercased `Path::extension()` first, with a fallback for dotfiles whose
//! only dot is the leading one (`.gitignore` -> `gitignore`, `.env` -> `env`), so a sanitized
//! list entry `gitignore` claims `.gitignore`. `lookup_name` reads a whole lowercased file name
//! with all leading dots stripped; the text gate asks extension list, names list, and
//! `is_extensionless` when `text_show_extensionless` is on
//! (`src/formats/routing.rs::{claim_text, named_as}`).
//!
//! Entry rules live beside the lists (`src/formats/lists/sanitize.rs::Entries`): `Bare` (default;
//! ASCII alnum + `+ - _`), `Compound` (`ARCHIVE` only; adds `.` for dotted `tar.gz` and `#`),
//! `Hashed` (`TEXT` extensions only; adds `#` for `C#`/`F#`), `Name` (`NAMES`; adds `.` for interior
//! dots).

use std::path::Path;

/// Test-only re-export of the `Bare` and `Compound` sanitizers under their historic names, so
/// tests reach them as `text_formats::sanitize_*`.
///
/// Running code imports them from `crate::formats::lists` instead
/// (`src/config/config/custom_presets.rs`, `src/config/config/ini_mapping.rs`). The other two
/// rules (`Entries::Hashed`, `Entries::Name`) are not re-exported here.
#[cfg(test)]
pub use crate::formats::lists::{sanitize_archive_extension_list, sanitize_extension_list};

/// Whether `path` names an HTML page: `lookup_extension` is `htm` or `html`, and no other name.
///
/// CONTRACT: name-only, like `src/readers/svg_preview.rs::is_svg_file`; case-insensitive via
/// `lookup_extension`, so `.html`/`.HTML` match and `.xhtml`, `page.html5`, `html` (no dot) and
/// `Makefile` do not. Whether HTML is drawn as a page is `render_html`'s switch
/// (`src/config/config/app_config.rs::AppConfig::render_html`, default false; `.xhtml` stays on
/// the text preview). Callers: `src/formats/routing.rs::drawn_by_of`,
/// `src/engines/webview_preview/api.rs::{draws, page_runs, page_runs_under}` and
/// `src/engines/webview_preview/host.rs`, `src/ui/preview_window/engine_render.rs::{
/// web_page_of, html_is_engine_drawn}`.
pub fn is_html_extension(path: &Path) -> bool {
    matches!(
        lookup_extension(path).as_deref(),
        Some("htm") | Some("html")
    )
}

/// Whether `path` has no extension: `lookup_extension` returns `None` or `Some("")`.
/// CONTRACT: true for `README`, `Makefile`, `notes`, and trailing-dot names (`file.` ->
/// `Some("")`); false for dotfiles (`.gitignore`, `.env`), empty names and `.`/`..`. Callers:
/// `src/formats/routing.rs::{claim_text, named_as}` behind `config.text_show_extensionless`.
pub fn is_extensionless(path: &Path) -> bool {
    let Some(name) = path.file_name().and_then(|n| n.to_str()) else {
        return false;
    };
    if name.is_empty() {
        return false;
    }
    match lookup_extension(path) {
        None => true,
        Some(ext) => ext.is_empty(),
    }
}

/// Extension `path` is looked up by: lowercased `Path::extension()`, else a single-dot
/// dotfile's leading dot stripped.
///
/// WHY not bare `Path::extension()`: `.gitignore` has no extension — the dot begins its name —
/// so the fallback strips the leading dot to `gitignore`, the form sanitized list entries are
/// written in (`gitignore` in an extension list claims `.gitignore`). `Path::extension()` wins
/// where there is one, so `.foo.bar` -> `bar`.
///
/// CONTRACT: `Some` is lowercase (`foo.HTML` -> `html`, trailing dot `foo.` -> `Some("")`);
/// `None` for extensionless names (`README`, `Makefile`) and non-UTF-8 names. Shared with every
/// other name-based gate: `src/formats/peazip_formats.rs::Backend::of`,
/// `src/formats/ebook_formats.rs::page_spelling`,
/// `src/formats/video_formats.rs::{matches_any_video_list, matches_any_video_list_in}`,
/// `src/formats/content_type/probe.rs::{read, classify}`.
pub(crate) fn lookup_extension(path: &Path) -> Option<String> {
    if let Some(extension) = path.extension().and_then(|ext| ext.to_str()) {
        return Some(extension.to_lowercase());
    }

    let name = path.file_name()?.to_str()?;
    let stripped = name.strip_prefix('.')?;
    (!stripped.is_empty() && !stripped.contains('.')).then(|| stripped.to_lowercase())
}

/// Whole-name lookup key for `path`: lowercased file name with all leading dots stripped.
///
/// CONTRACT: `None` for no UTF-8 file name or an empty name; otherwise
/// `trim_start_matches('.')`, so `.gitignore` and `gitignore` are one key and a name of only
/// dots gives `Some("")`. Matches `[text] names` entries, which `sanitize_names` strips the
/// same way (`src/formats/lists/sanitize.rs::sanitize_names`).
fn lookup_name(path: &Path) -> Option<String> {
    let name = path.file_name()?.to_str()?.to_lowercase();
    if name.is_empty() {
        return None;
    }
    Some(name.trim_start_matches('.').to_string())
}

/// Whether `lookup_extension(path)` is in `extensions` (a configured `Entries::Bare` or
/// `Hashed` list; entries already lowercase). Callers: `List::claims` in
/// `src/formats/lists/list_store.rs`, `src/formats/archive_formats.rs::claims_in`,
/// `src/readers/pdf_preview.rs::is_pdf_file_in_of`.
pub fn matches_configured_extension(path: &Path, extensions: &[String]) -> bool {
    let Some(extension) = lookup_extension(path) else {
        return false;
    };

    extensions.contains(&extension)
}

/// Whether `lookup_name(path)` is in `names` (the configured `[text] names` list,
/// `Entries::Name`; entries already lowercase and dot-stripped). Caller:
/// `src/formats/lists/list_store.rs::List::claims` (`Entries::Name`).
pub fn matches_configured_name(path: &Path, names: &[String]) -> bool {
    let Some(name) = lookup_name(path) else {
        return false;
    };

    names.contains(&name)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `sanitize_extension_list` (`Entries::Bare`): trims, strips all leading dots, lowercases,
    /// keeps first-seen order, drops duplicates and entries outside ASCII alnum + `+ - _`.
    ///
    /// Pinned directly rather than through a `List` row because `Bare` is shared by every row
    /// except `ARCHIVE` (`Compound`), `TEXT` (`Hashed`) and `NAMES` (`Name`); per-row tests each
    /// sample one list, not the rule.
    #[test]
    fn a_sanitized_list_drops_a_leading_dot_a_duplicate_and_anything_that_is_not_an_extension() {
        let typed = sanitize_extension_list(" .ZIP , zip,,book*.azw,epub,..,tar.gz");

        // `book*.azw` carries `*`/`.`, `tar.gz` carries `.`, `..` strips to empty: none is a
        // Bare entry, and the second `zip` is a duplicate.
        assert_eq!(typed, vec!["zip", "epub"]);
    }

    /// `sanitize_archive_extension_list` (`Entries::Compound`): `Bare` plus `.` and `#`.
    ///
    /// `tar.gz` is a dotted compound name, not an extension: `claims_in`
    /// (`src/formats/archive_formats.rs::claims_in`) matches dotted entries against the
    /// lowercased whole-name tail, so dropping `.` here would stop `[archive]` claiming tarballs.
    /// Compound also allows `#` (`src/formats/lists/sanitize.rs::COMPOUND_EXTENSION_CHARS`);
    /// this test does not exercise that half.
    #[test]
    fn the_archive_list_is_the_one_that_keeps_a_dotted_compound_name() {
        let typed = sanitize_archive_extension_list(" .ZIP , zip,,nonsense*,docx,tar.gz");

        assert_eq!(typed, vec!["zip", "docx", "tar.gz"]);
    }

    /// `is_html_extension`: exactly `htm` and `html`, case-insensitive through
    /// `lookup_extension`.
    ///
    /// `.xhtml` stays XML on the text preview; `html` and `Makefile` have no extension to
    /// read; `page.html.gz` and `page.html5` are different extensions.
    #[test]
    fn a_page_of_html_is_one_of_two_names() {
        for name in [
            "page.html",
            "page.htm",
            "PAGE.HTML",
            "Page.HtM",
            "some/deeper/page.HTML",
        ] {
            assert!(is_html_extension(Path::new(name)), "`{name}` is a page");
        }

        for name in [
            "page.xhtml",
            "page.xml",
            "page.html.gz",
            "page.html5",
            "html",
            "page.txt",
            "Makefile",
        ] {
            assert!(
                !is_html_extension(Path::new(name)),
                "`{name}` is not one of the two names"
            );
        }
    }

    /// `is_extensionless`: true for no-extension names and trailing-dot names
    /// (`Path::extension()` is `Some("")`); false for dotfiles, empty, `.` and `..`.
    #[test]
    fn extensionless_identifies_files_without_extensions() {
        for name in [
            "Makefile",
            "README",
            "LICENSE",
            "notes",
            "some/sub/folder/plain_file",
            "file_with_trailing_dot.",
        ] {
            assert!(
                is_extensionless(Path::new(name)),
                "`{name}` should be extensionless"
            );
        }

        for name in [
            "file.txt",
            "file.rs",
            "archive.tar.gz",
            ".gitignore",
            ".env",
            "",
            ".",
            "..",
        ] {
            assert!(
                !is_extensionless(Path::new(name)),
                "`{name}` should not be extensionless"
            );
        }
    }
}
