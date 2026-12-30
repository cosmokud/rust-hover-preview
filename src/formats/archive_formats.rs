//! Name-based archive classification: whether an extension list claims a file name.
//!
//! CONTRACT: `claims_in(path, extensions)` is true when `path`'s last extension (lowercased by
//! `src/formats/text_formats.rs::matches_configured_extension`) is in the list, or when a dotted
//! entry (e.g. `tar.gz`) matches the lowercased file name's `.`-prefixed tail. The archive row
//! `lists::ARCHIVE` (`src/formats/lists/list_store.rs`) uses `Entries::Compound`, whose
//! sanitiser `src/formats/lists/sanitize.rs::sanitize_archive_extension_list` allows `.`, so the
//! tarball's compound name survives sanitizing and matching as one rule.
//!
//! The list itself is a `crate::formats::lists` row; nothing here opens the file. What can open
//! it is `src/readers/archive_listing.rs::kind_of`: header bytes first (`PROBE_BYTES`), the
//! extension as fallback. Split is deliberate: the hover gate asks the name question of every
//! item the pointer touches, and a synchronizing provider's placeholder is a directory entry
//! that can be answered from metadata but must not be opened, because opening starts the
//! download (`src/shell/cloud_files.rs::needs_download`).

use crate::formats::text_formats;
use std::path::Path;

/// Whether `extensions` claims `path`: its last extension, or for dotted entries the
/// `.`-prefixed tail of its lowercased file name.
///
/// CONTRACT: extension comparison is case-insensitive (file extension lowercased, entries
/// expected lowercased as `sanitize_archive_extension_list` emits); dotted entries match the
/// whole-name tail only (`sources.TAR.GZ`), so a bare `notes.gz` needs `gz` listed explicitly.
/// Callers: `src/formats/routing.rs::named_as` (Archives arm, `lists::ARCHIVE.entries`),
/// `src/formats/lists/list_store.rs::List::claims` (`Entries::Compound`),
/// `src/config/config/app_config.rs::AppConfig::excludes`,
/// `src/formats/peazip_formats.rs::is_custom_preview`,
/// `src/shell/explorer_hook/hook_session.rs::HookSession::is_custom_preview`.
pub fn claims_in(path: &Path, extensions: &[String]) -> bool {
    if text_formats::matches_configured_extension(path, extensions) {
        return true;
    }

    let Some(name) = path.file_name().and_then(|name| name.to_str()) else {
        return false;
    };
    let name = name.to_ascii_lowercase();

    extensions
        .iter()
        .any(|extension| extension.contains('.') && name.ends_with(&format!(".{extension}")))
}

#[cfg(test)]
mod tests {
    use crate::formats::lists::{sanitize_archive_extension_list, DEFAULT_ARCHIVE_EXTENSIONS};
    use std::path::PathBuf;

    fn list() -> Vec<String> {
        sanitize_archive_extension_list(DEFAULT_ARCHIVE_EXTENSIONS)
    }

    #[test]
    fn keeps_the_dotted_entry_the_tarball_needs() {
        let extensions = list();
        assert!(extensions.contains(&"tar.gz".to_string()));
        assert!(extensions.contains(&"zip".to_string()));
        // Sanitizer contract: trims, strips leading dots, lowercases, dedups; `nonsense*` is
        // dropped because `*` is outside COMPOUND_EXTENSION_CHARS (alnum + `.+-_#`).
        let typed = sanitize_archive_extension_list(".ZIP, tar.gz ,nonsense*,,docx");
        assert_eq!(typed, vec!["zip", "tar.gz", "docx"]);
    }

    #[test]
    fn matches_names_the_way_the_list_writes_them() {
        let config = crate::config::config::AppConfig::default();

        assert!(crate::formats::lists::ARCHIVE
            .claims(&PathBuf::from(r"C:\downloads\release.zip"), &config));
        assert!(crate::formats::lists::ARCHIVE
            .claims(&PathBuf::from(r"C:\downloads\sources.tar.gz"), &config));
        assert!(crate::formats::lists::ARCHIVE
            .claims(&PathBuf::from(r"C:\downloads\sources.TAR.GZ"), &config));
        assert!(crate::formats::lists::ARCHIVE
            .claims(&PathBuf::from(r"C:\downloads\archive.tgz"), &config));
        // `notes.gz`: `gz` is not in DEFAULT_ARCHIVE_EXTENSIONS (only `tar.gz` and `tgz`
        // cover gzip), and the dotted `tar.gz` entry requires the full `.tar.gz` tail; `docx`
        // is not an archive name either.
        assert!(!crate::formats::lists::ARCHIVE
            .claims(&PathBuf::from(r"C:\downloads\notes.gz"), &config));
        assert!(!crate::formats::lists::ARCHIVE
            .claims(&PathBuf::from(r"C:\downloads\report.docx"), &config));
    }
}
