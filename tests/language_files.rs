//! The language files a clone carries, held to the rules the app reads them by.
//!
//! `build.rs` bakes every `lang/*.json` into the binary and fails on a file that will not parse,
//! on a value that is not text and on a missing `_name` — the things a build cannot start with.
//! What is checked here is what the build lets through: that the English file is the template every
//! other file is written against, that a translation carries every placeholder its English line
//! does, and that the code and the English file name the same keys — a key the code looks up and
//! the file never had, and a key the file keeps and the code stopped reading.
//!
//! The scan of `src/` reads the tree the way `no_path_leaks` reads it: the files a clone receives,
//! from `CARGO_MANIFEST_DIR`, with comments stripped so a key named in an explanation is not a key
//! looked up.

use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::path::{Path, PathBuf};

fn manifest() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
}

/// Every `lang/*.json`, by file stem, with its parsed object — `_`-prefixed files are not
/// languages and none exists in the tree (the template is written into the user's folder at run
/// time).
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

/// A language file as a map of key to text, with what a hand-edited file can get wrong checked as
/// it is read: a duplicate key is refused here rather than silently taking the last one, because a
/// translator editing the first of two `"tray.pin_mode"` lines would never see their change.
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

/// The `{name}` placeholders a template carries, as the set of names.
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

/// Every string literal in the tree's Rust source, with line comments stripped — the same reading
/// of the source `no_path_leaks` makes, so a key in an explanation is not taken for one the code
/// looks up.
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

/// The prefixes a key in the language files carries: every key is one of these surfaces followed
/// by a dot. A literal made of one of these shapes is a key whether a `tr!` names it or a table
/// the code keeps does.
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

/// The English file is present, named properly, carries `_name`, and every other baked file is a
/// file of keys the English file has — a translation of a key that is no key is a line nobody will
/// ever read.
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

/// The `{name}` placeholders of a translated line are the English line's own: a translation that
/// drops one silently drops the value the app fills in, and one that adds a name no argument
/// answers to shows the braces to the user.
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

/// The English file and the code name the same keys: every key-looking literal in `src/` exists in
/// `lang/en-US.json` — the compile-time check `tr!` makes for a literal it sees, and this covers
/// the tables and the tests too — and every key `lang/en-US.json` carries is read somewhere. A
/// key left behind after a string stops being read is a line a translator would spend time on for
/// nothing.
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
        // A test's own strings are its fixtures rather than keys the app reads — a trace line
        // that happens to begin with a surface's name is nobody's key — so only the tree's own
        // code is asked to answer for every key-shaped literal it writes.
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
