//! Entry rules for extension/name lists: the `Entries` enum, its four character tables, and the
//! shared sanitiser they dispatch to.
//!
//! Deliberately list-agnostic: no list, section, or format knowledge. Rows in
//! `src/formats/lists/list_store.rs` choose a rule by `Entries` variant, not by function pointer.

/// Entry rule for one list row: which non-alphanumeric characters an entry may contain.
///
/// WHY a character table rather than a function pointer: a row naming a sanitizer function could
/// name one that does not exist, and the four rules differ only in allowed characters.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Entries {
    /// Bare extension: ASCII alphanumerics plus `+`, `-`, `_`; no `.` or `#`.
    /// Used by every row except `ARCHIVE` (`Compound`), `TEXT` (`Hashed`) and `NAMES` (`Name`).
    Bare,
    /// Extensions and dotted compounds: `Bare` chars plus `.` and `#`.
    /// `ARCHIVE` only; keeps `tar.gz`, which `src/formats/archive_formats.rs::claims_in` matches
    /// against the lowercased file-name tail (the last extension `gz` is not an archive alone).
    Compound,
    /// Extensions plus `#`: `Bare` chars plus `#`. `TEXT` only row using this rule
    /// (`[text] extensions`): keeps `C#` and `F#` sources.
    Hashed,
    /// File names, not extensions: ASCII alphanumerics plus `.`, `-`, `_`. `NAMES` only
    /// (`[text] names`). `sanitized_list` strips leading dots (`.gitignore` -> `gitignore`) and
    /// keeps interior ones (`cmakelists.txt`).
    Name,
}

impl Entries {
    /// Sanitises one raw comma-separated list by this row's rule: dispatches to
    /// `sanitize_extension_list`, `sanitize_archive_extension_list`, `sanitize_extensions`, or
    /// `sanitize_names`.
    pub(super) fn sanitize(self, list: &str) -> Vec<String> {
        match self {
            Entries::Bare => sanitize_extension_list(list),
            Entries::Compound => sanitize_archive_extension_list(list),
            Entries::Hashed => sanitize_extensions(list),
            Entries::Name => sanitize_names(list),
        }
    }
}

/// `Entries::Bare` chars: `+`, `-`, `_` (ASCII alphanumerics are always allowed).
/// Deliberately excludes `#` (C#/F#) and `.` (compound names).
const PLAIN_EXTENSION_CHARS: &[char] = &['+', '-', '_'];
/// `Entries::Compound` chars: `Bare` plus `.` (dotted names such as `tar.gz`) and `#`.
const COMPOUND_EXTENSION_CHARS: &[char] = &['.', '+', '-', '_', '#'];
/// `Entries::Hashed` chars: `Bare` plus `#` for C#/F# sources.
const HASHED_EXTENSION_CHARS: &[char] = &['+', '-', '_', '#'];
/// `Entries::Name` chars: ASCII alphanumerics plus `.`, `-`, `_` for file names.
const NAME_CHARS: &[char] = &['.', '-', '_'];

/// Splits `list` on `,`, trims, strips all leading dots, lowercases, drops empty entries and any
/// entry containing a char outside ASCII alphanumerics + `allowed`, then dedups.
///
/// CONTRACT: output is non-empty, unique, lowercase ASCII entries (alnum + `allowed`) in
/// first-seen input order. Leading-dot stripping lets `py` and `.py` both mean `py`; dropping
/// implausible entries keeps a stray path or sentence from becoming a match.
fn sanitized_list(list: &str, allowed: &[char]) -> Vec<String> {
    let mut entries: Vec<String> = Vec::new();

    for entry in list.split(',') {
        let entry = entry.trim().trim_start_matches('.').to_lowercase();
        if entry.is_empty()
            || !entry
                .chars()
                .all(|c| c.is_ascii_alphanumeric() || allowed.contains(&c))
        {
            continue;
        }

        // CONTRACT: first occurrence wins and order is preserved; a list is a set, and a duplicate
        // would be a second match for the same file.
        if !entries.iter().any(|held| held == &entry) {
            entries.push(entry);
        }
    }

    entries
}

/// `Entries::Bare` sanitiser: bare extensions only; XREF `PLAIN_EXTENSION_CHARS`,
/// `sanitized_list`.
pub fn sanitize_extension_list(list: &str) -> Vec<String> {
    sanitized_list(list, PLAIN_EXTENSION_CHARS)
}

/// `Entries::Compound` sanitiser: bare extensions plus dotted compounds such as `tar.gz`.
///
/// `tar.gz` is a whole-name suffix, not an extension (`gz` alone is not an archive);
/// `src/formats/archive_formats.rs::claims_in` matches dotted entries against the lowercased
/// file-name tail, so dropping `.` here would silently stop the list claiming `.tar.gz`.
pub fn sanitize_archive_extension_list(list: &str) -> Vec<String> {
    sanitized_list(list, COMPOUND_EXTENSION_CHARS)
}

/// `Entries::Hashed` sanitiser for `[text] extensions`: bare extensions plus `#` for `C#`/`F#`.
pub fn sanitize_extensions(list: &str) -> Vec<String> {
    sanitized_list(list, HASHED_EXTENSION_CHARS)
}

/// `Entries::Name` sanitiser for `[text] names`: file names, not extensions. Leading dots are
/// stripped (`.gitignore` stored as `gitignore`); interior dots are kept (`cmakelists.txt`).
pub fn sanitize_names(list: &str) -> Vec<String> {
    sanitized_list(list, NAME_CHARS)
}
