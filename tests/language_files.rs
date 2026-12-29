//! INVARIANT: `lang/*.json` template discipline, placeholder parity, and code<->English key
//! agreement — the rules `build.rs::bake_languages` does not enforce at build time.
//!
//! `build.rs::bake_languages` already fails the build on a bad locale filename, unreadable file,
//! invalid JSON, non-object top level, non-string value, or missing/blank `_name`. This suite
//! covers what it lets through:
//! - `lang/en-US.json` exists with `_name == "English"`; every locale file has a non-blank
//!   `_name`; every non-`_` key in a non-English file exists in English (missing keys fall back
//!   to English, extra keys are errors); locale stems that differ only by case are rejected (Windows).
//! - Every translated value's `{name}` placeholder set equals its English line's.
//! - Every key-shaped literal in non-test `src/` exists in `lang/en-US.json`; every non-`_` key
//!   in `lang/en-US.json` appears as a key-shaped literal somewhere in `src/`, tests included.
//!
//! `source_literals` walks `src/` on disk from `CARGO_MANIFEST_DIR` (not git-published files,
//! unlike `tests/no_path_leaks.rs`), stripping `//` tails so a key named in a line comment is not
//! read as a lookup.

use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::path::{Path, PathBuf};

fn manifest() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
}

/// Every non-`_` `lang/*.json` (case-insensitive extension) keyed by file stem, parsed with
/// `parse_object`; panics on unreadable file or bad JSON.
/// CONTRACT: `_`-prefixed stems are skipped as non-languages, matching `build.rs::bake_languages`
/// and the folder listing in `src/lang/mod.rs`; no `_`-prefixed file is in `lang/` today.
fn language_files() -> BTreeMap<String, BTreeMap<String, String>> {
    let dir = manifest().join("lang");
    let entries = fs::read_dir(&dir).expect("the `lang` folder is in the tree");
    let mut files = BTreeMap::new();

    for entry in entries {
        let path = entry.expect("a readable entry in `lang`").path();
        let is_json = path
            .extension()
            .and_then(|extension| extension.to_str())
            .is_some_and(|extension| extension.eq_ignore_ascii_case("json"));
        if !is_json {
            continue;
        }
        let stem = path
            .file_stem()
            .and_then(|stem| stem.to_str())
            .expect("a file name that is text")
            .to_string();
        if stem.starts_with('_') {
            continue;
        }
        let text = fs::read_to_string(&path)
            .unwrap_or_else(|error| panic!("`lang/{stem}.json` could not be read: {error}"));
        files.insert(stem, parse_object(&text, &path));
    }

    files
}

/// A language file as `key -> text`, rejecting what a hand-edited file gets wrong.
/// Panics on bad JSON, non-object top level, non-string value, and blank text (blank entries are
/// dropped by `src/lang/mod.rs::parse_lenient` and fall through to English, so they must be
/// deleted rather than left empty).
/// Duplicate top-level keys are refused before `serde_json` (which would silently keep the last),
/// so a translator editing the first of two `"tray.pin_mode"` lines gets an error.
/// GOTCHA: the duplicate scan is line-based and only sees keys whose line starts with `"` and is
/// followed by `:`.
fn parse_object(text: &str, path: &Path) -> BTreeMap<String, String> {
    let name = path.file_name().unwrap_or_default().to_string_lossy();

    let mut seen: BTreeSet<String> = BTreeSet::new();
    for line in text.lines() {
        let trimmed = line.trim_start();
        if !trimmed.starts_with('"') {
            continue;
        }
        let Some(end) = trimmed[1..].find('"') else {
            continue;
        };
        let after = trimmed[1 + end + 1..].trim_start();
        if !after.starts_with(':') {
            continue;
        }
        let raw = &trimmed[..end + 2];
        let key: String = serde_json::from_str(raw)
            .unwrap_or_else(|error| panic!("`{name}`: bad key {raw}: {error}"));
        assert!(
            seen.insert(key.clone()),
            "`{name}`: `{key}` is written more than once"
        );
    }

    let value: serde_json::Value =
        serde_json::from_str(text).unwrap_or_else(|error| panic!("`{name}` is not JSON: {error}"));
    let object = value
        .as_object()
        .unwrap_or_else(|| panic!("`{name}` does not hold an object"));

    let mut map = BTreeMap::new();
    for (key, value) in object {
        let string = value
            .as_str()
            .unwrap_or_else(|| panic!("`{name}`: `{key}` is not text"));
        assert!(
            !string.trim().is_empty(),
            "`{name}`: `{key}` is blank — a blank value is a key with nothing to say, and the \
             chain falls through it to English; delete it rather than leaving it empty"
        );
        map.insert(key.clone(), string.to_string());
    }
    map
}

/// The `{name}` placeholder names a template carries, as a set.
/// UNIT: a name is a non-empty run of ASCII alphanumeric / `_` between `{` and `}`; any other
/// brace pair is ignored, and an unmatched `{` ends the scan.
fn placeholders(text: &str) -> BTreeSet<String> {
    let mut names = BTreeSet::new();
    let mut rest = text;
    while let Some(open) = rest.find('{') {
        let after = &rest[open + 1..];
        match after.find('}') {
            Some(close) => {
                let name = &after[..close];
                if !name.is_empty() && name.chars().all(|c| c.is_ascii_alphanumeric() || c == '_') {
                    names.insert(name.to_string());
                }
                rest = &after[close + 1..];
            }
            None => break,
        }
    }
    names
}

/// Every string literal in `src/**/*.rs` as `(repo-relative path with '/', decoded value)`.
/// Walks `src/` on disk from `CARGO_MANIFEST_DIR` (not git-published files; contrast
/// `tests/no_path_leaks.rs::published_files`).
/// Strips a `//` tail only when an even number of `"` precedes it, so a key in a trailing line
/// comment is not read as a lookup; `\n`/`\t`/`\r` decode, any other `\x` yields `x`.
/// GOTCHA: block comments, raw strings, and char literals are not parsed; a line with an odd
/// number of `"` before `//` keeps the whole line.
fn source_literals() -> Vec<(String, String)> {
    let mut literals = Vec::new();
    let mut stack = vec![manifest().join("src")];
    while let Some(dir) = stack.pop() {
        for entry in fs::read_dir(&dir).expect("a readable source folder") {
            let path = entry.expect("a readable entry").path();
            if path.is_dir() {
                stack.push(path);
            } else if path.extension().is_some_and(|extension| extension == "rs") {
                let text = fs::read_to_string(&path).expect("a readable source file");
                let name = path
                    .strip_prefix(manifest())
                    .unwrap_or(&path)
                    .to_string_lossy()
                    .replace('\\', "/");
                for line in text.lines() {
                    let code = match line.find("//") {
                        Some(at) if line[..at].matches('"').count() % 2 == 0 => &line[..at],
                        _ => line,
                    };
                    let bytes: Vec<char> = code.chars().collect();
                    let mut i = 0;
                    while i < bytes.len() {
                        if bytes[i] != '"' {
                            i += 1;
                            continue;
                        }
                        let mut value = String::new();
                        i += 1;
                        while i < bytes.len() && bytes[i] != '"' {
                            if bytes[i] == '\\' && i + 1 < bytes.len() {
                                i += 1;
                                let escaped = bytes[i];
                                value.push(match escaped {
                                    'n' => '\n',
                                    't' => '\t',
                                    'r' => '\r',
                                    other => other,
                                });
                            } else {
                                value.push(bytes[i]);
                            }
                            i += 1;
                        }
                        i += 1;
                        literals.push((name.clone(), value));
                    }
                }
            }
        }
    }
    literals
}

/// Surface prefixes of every translation key: all non-`_` keys in `lang/en-US.json` start with one
/// of these plus `.`.
/// A literal starting with one of these and at least one more byte is key-shaped, whether `tr!`
/// names it or a table keeps it (`looks_like_key`).
const KEY_PREFIXES: &[&str] = &[
    "tray.",
    "kind.",
    "dialog.",
    "pin.",
    "card.",
    "settings.",
    "tip.",
];

fn looks_like_key(text: &str) -> bool {
    KEY_PREFIXES
        .iter()
        .any(|prefix| text.starts_with(prefix) && text.len() > prefix.len())
}

/// INVARIANT: `lang/en-US.json` exists with `_name == "English"`; every locale file has a
/// non-blank `_name`; every non-`_` key in a non-English file exists in English (omitting keys is
/// allowed — English answers them; extra keys are errors); locale stems that differ only by case
/// are rejected because Windows gives them one file.
#[test]
fn english_is_the_template_and_every_other_file_is_written_against_it() {
    let files = language_files();
    let english = files
        .get("en-US")
        .expect("`lang/en-US.json` is in the tree: it is the template");

    assert_eq!(
        english.get("_name").map(String::as_str),
        Some("English"),
        "the English file names itself `_name`"
    );

    for (locale, map) in &files {
        assert!(
            map.contains_key("_name"),
            "`lang/{locale}.json` carries no `_name`: it is what the language is listed under"
        );
        assert!(
            !map.get("_name").is_some_and(|name| name.trim().is_empty()),
            "`lang/{locale}.json`'s `_name` is blank"
        );
        if locale == "en-US" {
            continue;
        }
        for key in map.keys().filter(|key| !key.starts_with('_')) {
            assert!(
                english.contains_key(key),
                "`lang/{locale}.json` carries `{key}`, which `lang/en-US.json` does not: a \
                 translation may leave a key out — English answers for it — but a key of its own \
                 is one the app never reads"
            );
        }
    }

    let mut lowered: BTreeMap<String, &String> = BTreeMap::new();
    for locale in files.keys() {
        if let Some(other) = lowered.insert(locale.to_lowercase(), locale) {
            panic!("`{locale}` and `{other}` are one file on Windows: locale codes differ by case");
        }
    }
}

/// CONTRACT: for every non-`_` key English has, each translation's `{name}` placeholder set
/// equals English's. A dropped placeholder loses the filled-in value; an extra one shows raw
/// braces to the user. Keys absent from English are skipped.
#[test]
fn every_translation_keeps_its_placeholders() {
    let files = language_files();
    let english = files.get("en-US").expect("en-US is in the tree");

    for (locale, map) in &files {
        for (key, value) in map.iter().filter(|(key, _)| !key.starts_with('_')) {
            let Some(source) = english.get(key) else {
                continue;
            };
            let wanted = placeholders(source);
            let held = placeholders(value);
            assert_eq!(
                held, wanted,
                "`lang/{locale}.json`: `{key}` holds placeholders {held:?} where the English line \
                 holds {wanted:?}"
            );
        }
    }
}

/// CONTRACT: code<->English key parity, extending `tr!`/`trf!`'s compile-time `lang::checked`
/// check to every key-shaped literal in `src/`:
/// - Every key-shaped literal in non-test `src/` (path without `/tests/`, name not ending
///   `tests.rs`) exists in `lang/en-US.json`.
/// - Every non-`_` key in `lang/en-US.json` appears as a key-shaped literal somewhere in `src/`,
///   test modules included; test literals count as uses but are exempt from the existence check
///   (they are fixtures, not app lookups).
///
/// GOTCHA: key-shaped = `looks_like_key` and no space or newline in the literal.
#[test]
fn the_code_and_the_english_file_name_the_same_keys() {
    let files = language_files();
    let english = files.get("en-US").expect("en-US is in the tree");
    let literals = source_literals();

    let mut used: BTreeSet<String> = BTreeSet::new();
    for (file, literal) in &literals {
        if !looks_like_key(literal) || literal.contains(' ') || literal.contains('\n') {
            continue;
        }
        used.insert(literal.clone());
        // Test literals still count as uses above, but are fixtures rather than app lookups:
        // only non-test code must answer for every key-shaped literal it writes.
        if file.contains("/tests/") || file.ends_with("tests.rs") {
            continue;
        }
        assert!(
            english.contains_key(literal),
            "{file}: the key `{literal}` is not in `lang/en-US.json`"
        );
    }

    for key in english.keys().filter(|key| !key.starts_with('_')) {
        assert!(
            used.contains(key),
            "`lang/en-US.json` carries `{key}`, and nothing in `src/` reads it: drop it from the \
             language files, or name it where it belongs"
        );
    }
}
