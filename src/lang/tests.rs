//! Contract tests for the language chain in `src/lang/mod.rs`:
//! - lookup order: folder file > baked locale > baked English (`table_for`), and an unknown key
//!   falls back to the key itself in `translate`;
//! - user files: UTF-8/UTF-16 BOM decoding, lenient JSON parse (non-strings and blank values
//!   omitted), a broken file contributes no entries and sets `LocaleInfo::file_error`;
//! - writes: `merge_missing` fills missing/blank keys from baked-over-English without replacing
//!   existing non-blank values, `use_built_in` renames `<locale>.json` to `.json.bak`, switching
//!   seeds only the chosen language's file and never overwrites an existing file.
//!
//! Each test builds locales in memory or uses `Folder` (a `ConfigFolderOfItsOwn` guard) so its
//! `lang` folder is under `%TEMP%`, never the machine's. Under `cfg(test)` `STORE` is thread-local
//! (`src/lang/mod.rs::STORE`) while `CONFIG` is process-wide.

use std::collections::BTreeMap;

use super::*;

fn map(pairs: &[(&str, &str)]) -> BTreeMap<String, String> {
    pairs
        .iter()
        .map(|(key, value)| ((*key).to_string(), (*value).to_string()))
        .collect()
}

fn locale(code: &str, baked: Option<&[(&str, &str)]>, user: Option<&[(&str, &str)]>) -> Locale {
    Locale::with_baked_map(
        code,
        baked.map(map),
        user.map(|pairs| UserCopy {
            strings: map(pairs),
            error: None,
        }),
    )
}

/// Per-key lookup chain (`table_for`): user file > baked locale > baked English.
#[test]
fn the_user_file_wins_then_the_baked_language_then_english() {
    let locales = vec![
        locale(
            "en-US",
            Some(&[("a", "English A"), ("b", "English B"), ("c", "English C")]),
            None,
        ),
        locale(
            "ja-JP",
            Some(&[("a", "日本語 A"), ("b", "日本語 B")]),
            Some(&[("a", "ユーザーの A")]),
        ),
    ];

    let table = table_for("ja-JP", &locales);

    assert_eq!(table.get("a").map(String::as_str), Some("ユーザーの A"));
    assert_eq!(table.get("b").map(String::as_str), Some("日本語 B"));
    assert_eq!(table.get("c").map(String::as_str), Some("English C"));
}

/// A stale user file gains newer release keys from the same locale's baked file, no rewrite
/// required; user values still win where present.
#[test]
fn a_stale_user_file_gains_new_keys_without_being_rewritten() {
    let locales = vec![
        locale(
            "en-US",
            Some(&[("old", "Old"), ("new", "New English")]),
            None,
        ),
        locale(
            "ja-JP",
            Some(&[("old", "古い"), ("new", "新しい")]),
            Some(&[("old", "ユーザーの古い")]),
        ),
    ];

    let table = table_for("ja-JP", &locales);

    assert_eq!(table.get("old").map(String::as_str), Some("ユーザーの古い"));
    assert_eq!(table.get("new").map(String::as_str), Some("新しい"));
}

/// Folder-only locale (no baked file): its own keys answer from the user file, untranslated keys
/// fall back to English.
#[test]
fn a_folder_only_language_falls_back_to_english() {
    let locales = vec![
        locale("en-US", Some(&[("a", "A"), ("b", "B")]), None),
        locale("pt-BR", None, Some(&[("a", "A em português")])),
    ];

    let table = table_for("pt-BR", &locales);

    assert_eq!(table.get("a").map(String::as_str), Some("A em português"));
    assert_eq!(table.get("b").map(String::as_str), Some("B"));
}

/// Unknown locale resolves to English (`table_for` returns the English base table).
#[test]
fn an_unknown_locale_reads_as_english() {
    let locales = vec![
        locale("en-US", Some(&[("a", "A")]), None),
        locale("ja-JP", Some(&[("a", "日本語")]), None),
    ];

    let table = table_for("xx-XX", &locales);

    assert_eq!(table.get("a").map(String::as_str), Some("A"));
}

/// `resolve_system`: exact Windows locale (case-insensitive) -> same primary language -> English;
/// empty system locale -> English.
#[test]
fn system_resolves_exactly_then_by_primary_language_then_english() {
    let locales = vec![
        locale("en-US", Some(&[("a", "A")]), None),
        locale("ja-JP", Some(&[("a", "日本語")]), None),
        locale("de-DE", Some(&[("a", "Deutsch")]), None),
    ];

    assert_eq!(resolve_system(&locales, "ja-JP"), "ja-JP");
    assert_eq!(resolve_system(&locales, "ja-jp"), "ja-JP");
    assert_eq!(resolve_system(&locales, "de-AT"), "de-DE");
    assert_eq!(resolve_system(&locales, "fr-FR"), "en-US");
    assert_eq!(resolve_system(&locales, ""), "en-US");
}

/// `resolve_system` picks the Chinese file by script: `zh-HK`/`zh-MO`/`zh-Hant` -> `zh-TW`;
/// `zh-SG`/`zh-Hans` -> `zh-CN`; exact `zh-CN`/`zh-TW` -> themselves.
#[test]
fn system_resolves_chinese_by_its_script() {
    let locales = vec![
        locale("en-US", Some(&[("a", "A")]), None),
        locale("zh-CN", Some(&[("a", "简体")]), None),
        locale("zh-TW", Some(&[("a", "繁體")]), None),
    ];

    assert_eq!(resolve_system(&locales, "zh-CN"), "zh-CN");
    assert_eq!(resolve_system(&locales, "zh-TW"), "zh-TW");
    assert_eq!(resolve_system(&locales, "zh-SG"), "zh-CN");
    assert_eq!(resolve_system(&locales, "zh-Hans"), "zh-CN");
    assert_eq!(resolve_system(&locales, "zh-HK"), "zh-TW");
    assert_eq!(resolve_system(&locales, "zh-MO"), "zh-TW");
    assert_eq!(resolve_system(&locales, "zh-Hant"), "zh-TW");
}

/// `resolve`: explicit code matches case-insensitively and returns the loaded file's spelling;
/// unknown code -> English; blank or `system` -> `resolve_system` with the supplied machine locale.
#[test]
fn a_code_setting_resolves_without_regard_to_case() {
    let locales = vec![
        locale("en-US", Some(&[("a", "A")]), None),
        locale("ja-JP", Some(&[("a", "日本語")]), None),
    ];

    assert_eq!(resolve("ja-jp", &locales, ""), "ja-JP");
    assert_eq!(resolve("xx-XX", &locales, ""), "en-US");
    assert_eq!(resolve("", &locales, "ja-JP"), "ja-JP");
    assert_eq!(resolve("system", &locales, "ja-JP"), "ja-JP");
}

/// `parse_lenient`: whitespace-only string entries and non-string JSON values (number, object,
/// null) are omitted; only non-blank string entries are kept.
#[test]
fn blank_and_non_string_entries_answer_for_nothing() {
    let parsed = parse_lenient(
        r#"{ "empty": "  ", "number": 4, "nested": {"a": "b"}, "null": null, "text": "ok" }"#,
    )
    .expect("the object parses");

    assert!(!parsed.contains_key("empty"));
    assert!(!parsed.contains_key("number"));
    assert!(!parsed.contains_key("nested"));
    assert!(!parsed.contains_key("null"));
    assert_eq!(parsed.get("text").map(String::as_str), Some("ok"));
}

/// `parse_lenient`: invalid JSON and non-object JSON (array, string) return `Err`, never an empty
/// translation (`UserCopy::error` carries it to the tray row).
#[test]
fn a_file_that_is_not_a_language_file_is_an_error() {
    assert!(parse_lenient("{ not json").is_err());
    assert!(parse_lenient("[\"a\"]").is_err());
    assert!(parse_lenient(r#""a string""#).is_err());
}

/// `decode_text`: UTF-8 BOM is stripped; UTF-16 LE/BE with BOM decodes by the BOM's endianness
/// (Notepad "Unicode"); plain UTF-8 without BOM also decodes.
#[test]
fn text_decoding_takes_the_editors_byte_order_marks() {
    let mut utf8 = vec![0xEF, 0xBB, 0xBF];
    utf8.extend_from_slice("{\"a\":\"日本語\"}".as_bytes());
    assert_eq!(decode_text(&utf8).as_deref(), Some("{\"a\":\"日本語\"}"));

    let source: Vec<u16> = "{\"a\":\"日本語\"}".encode_utf16().collect();
    let mut utf16le = vec![0xFF, 0xFE];
    for unit in &source {
        utf16le.extend_from_slice(&unit.to_le_bytes());
    }
    assert_eq!(decode_text(&utf16le).as_deref(), Some("{\"a\":\"日本語\"}"));

    let mut utf16be = vec![0xFE, 0xFF];
    for unit in &source {
        utf16be.extend_from_slice(&unit.to_be_bytes());
    }
    assert_eq!(decode_text(&utf16be).as_deref(), Some("{\"a\":\"日本語\"}"));
}

/// `fill`: single pass; inserted values are never rescanned for placeholders; unknown placeholders
/// stay verbatim; an unmatched `{` leaves the rest unchanged.
#[test]
fn fill_replaces_once_and_leaves_unknown_placeholders_alone() {
    assert_eq!(
        fill("Enable Preview ({key})", &[("key", "F7")]),
        "Enable Preview (F7)"
    );
    assert_eq!(
        fill("{label} (Default)", &[("label", "4 GB")]),
        "4 GB (Default)"
    );
    assert_eq!(
        fill("{a} and {b}", &[("a", "{b}"), ("b", "x")]),
        "{b} and x"
    );
    assert_eq!(fill("{a} {unknown}", &[("a", "x")]), "x {unknown}");
    assert_eq!(fill("no braces", &[("a", "x")]), "no braces");
    assert_eq!(fill("open { brace", &[("a", "x")]), "open { brace");
}

/// `missing_count`: non-`_` keys in the English table that the user's file lacks or holds blank;
/// 0 when there is no user file or `UserCopy::error` is set (the row reports the error instead).
#[test]
fn missing_count_is_what_the_file_lacks() {
    let english = map(&[("_name", "English"), ("a", "A"), ("b", "B"), ("c", "C")]);

    let partial = Locale::with_baked_map(
        "ja-JP",
        None,
        Some(UserCopy {
            strings: map(&[("_name", "日本語"), ("a", "あ")]),
            error: None,
        }),
    );
    assert_eq!(missing_count(&partial, Some(&english)), 2);

    let complete = Locale::with_baked_map(
        "ja-JP",
        None,
        Some(UserCopy {
            strings: map(&[("_name", "日本語"), ("a", "あ"), ("b", "び"), ("c", "し")]),
            error: None,
        }),
    );
    assert_eq!(missing_count(&complete, Some(&english)), 0);

    let none = locale("ja-JP", None, None);
    assert_eq!(missing_count(&none, Some(&english)), 0);

    let broken = Locale::with_baked_map(
        "ja-JP",
        None,
        Some(UserCopy {
            strings: BTreeMap::new(),
            error: Some("not JSON".to_string()),
        }),
    );
    assert_eq!(missing_count(&broken, Some(&english)), 0);
}

/// `display_name`: user `_name` (trimmed non-empty) -> baked `_name` -> locale code.
#[test]
fn a_language_is_named_by_its_own_file() {
    assert_eq!(
        display_name(&locale("ja-JP", Some(&[("_name", "日本語")]), None)),
        "日本語"
    );
    assert_eq!(
        display_name(&locale(
            "ja-JP",
            Some(&[("_name", "日本語")]),
            Some(&[("_name", "にほんご")])
        )),
        "にほんご"
    );
    assert_eq!(display_name(&locale("xx-XX", None, None)), "xx-XX");
}

/// `preferred_face` by primary subtag: `ja` -> `Yu Gothic UI`, `zh` (any script) ->
/// `Microsoft YaHei UI`, `ko` -> `Malgun Gothic`; everything else -> `None` (caller `ui_face`
/// keeps `DEFAULT_FACE` = `Segoe UI` when `None` or the face is unavailable).
#[test]
fn a_cjk_language_asks_for_its_own_face_and_the_rest_keep_segoe_ui() {
    assert_eq!(preferred_face("ja-JP"), Some("Yu Gothic UI"));
    assert_eq!(preferred_face("zh-Hans-CN"), Some("Microsoft YaHei UI"));
    assert_eq!(preferred_face("ko-KR"), Some("Malgun Gothic"));
    assert_eq!(preferred_face("en-US"), None);
    assert_eq!(preferred_face("fr"), None);
}

/// Per-test folder fixture: holds `ConfigFolderOfItsOwn` (a `%TEMP%` config folder whose `lang`
/// subfolder is `self.lang`) for this thread. `drop` resets `CONFIG.language` to
/// `DEFAULT_LANGUAGE` because `CONFIG` is process-wide while `STORE` is thread-local.
struct Folder {
    _guard: crate::config::config::ConfigFolderOfItsOwn,
    lang: PathBuf,
}

impl Folder {
    fn take() -> Self {
        let guard = crate::config::config::ConfigFolderOfItsOwn::take();
        let lang = dir().expect("the test folder answers with a lang folder of its own");
        fs::create_dir_all(&lang).expect("a lang folder of the test's own");
        Self {
            _guard: guard,
            lang,
        }
    }

    fn write(&self, name: &str, text: &str) -> PathBuf {
        let path = self.lang.join(name);
        fs::write(&path, text).expect("a language file of the test's own");
        path
    }
}

impl Drop for Folder {
    fn drop(&mut self) {
        crate::config::commit_config(|config| {
            config.language = crate::config::config::DEFAULT_LANGUAGE.to_string();
        });
    }
}

/// Set `CONFIG.language` via `commit_config` (persists config in this thread's folder), then call
/// `boot()` to rebuild this thread's `STORE` from that folder.
fn boot_in(folder: &Folder, setting: &str) {
    crate::config::commit_config(|config| {
        config.language = setting.to_string();
    });
    boot();
    let _ = folder;
}

/// `boot` reads the folder once: user file overrides per key over the baked locale, missing keys
/// come from the baked locale, and `_`-prefixed files (e.g. `_template.json`) are not languages.
#[test]
fn boot_reads_the_folder_over_the_baked_file() {
    let folder = Folder::take();
    folder.write(
        "ja-JP.json",
        r#"{ "_name": "日本語", "tray.language": "ユーザーの言語" }"#,
    );
    folder.write(
        "_template.json",
        r#"{ "_name": "English", "tray.language": "Template" }"#,
    );

    boot_in(&folder, "ja-JP");

    assert_eq!(resolved(), "ja-JP");
    assert_eq!(tr!("tray.language"), "ユーザーの言語");
    // Key absent from the user file falls through to the baked Japanese file.
    assert_eq!(tr!("tray.language.open_folder"), "言語フォルダーを開く");
    assert!(
        locales().iter().all(|locale| locale.code != "_template"),
        "the template is the app's own and never a listed language"
    );
}

/// Lazy baked-table parsing: `boot` parses English plus the locale in force; `locales()` lists
/// every baked language without parsing other tables; `set_language` parses only the chosen locale.
/// INVARIANT: startup work grows with two tables, not with the number of baked languages.
#[test]
fn only_the_language_in_force_is_parsed_until_another_is_chosen() {
    let folder = Folder::take();
    PARSED_BAKED.with(|parsed| parsed.borrow_mut().clear());

    boot_in(&folder, "ja-JP");
    let parsed = parsed_baked_codes();
    assert!(parsed.iter().any(|code| code == "ja-JP"));
    assert!(
        parsed.iter().all(|code| code == "en-US" || code == "ja-JP"),
        "boot parses only English and the language in force: {parsed:?}"
    );

    let listed = locales();
    assert_eq!(
        listed.len(),
        BAKED.len(),
        "the menu still lists every baked language"
    );
    assert!(
        listed
            .iter()
            .any(|locale| locale.code == "ja-JP" && locale.name == "日本語"),
        "with the name it is listed under"
    );
    let after_listing = parsed_baked_codes();
    assert!(
        after_listing
            .iter()
            .all(|code| code == "en-US" || code == "ja-JP"),
        "listing the languages parses no other table: {after_listing:?}"
    );

    set_language("de-DE");
    assert_eq!(resolved(), "de-DE");
    let after_switch = parsed_baked_codes();
    assert!(
        after_switch
            .iter()
            .all(|code| matches!(code.as_str(), "en-US" | "ja-JP" | "de-DE")),
        "switching parses only the chosen language: {after_switch:?}"
    );
}

/// Unparseable user file contributes no entries (baked locale still answers); `locales()` reports
/// `has_user_file = true`, `file_error = true`, `missing = 0`.
#[test]
fn a_broken_user_file_falls_back_to_the_baked_language() {
    let folder = Folder::take();
    folder.write("ja-JP.json", "{ not json");

    boot_in(&folder, "ja-JP");

    assert_eq!(resolved(), "ja-JP");
    assert_eq!(tr!("tray.language"), "言語");
    let info = locales()
        .into_iter()
        .find(|locale| locale.code == "ja-JP")
        .expect("the baked locale is listed");
    assert!(info.has_user_file);
    assert!(info.file_error);
    assert_eq!(info.missing, 0);
}

/// Folder-only language (`eo-EO.json`) is listed from the folder, answers its own keys, falls back
/// to English for untranslated keys, and takes its name from `_name`.
#[test]
fn a_language_only_the_folder_has_is_listed_and_answers() {
    let folder = Folder::take();
    folder.write(
        "eo-EO.json",
        r#"{ "_name": "Esperanto", "tray.language": "Lingvo" }"#,
    );

    boot_in(&folder, "eo-EO");

    assert_eq!(resolved(), "eo-EO");
    assert_eq!(tr!("tray.language"), "Lingvo");
    assert_eq!(tr!("tray.language.open_folder"), "Open Language Folder");
    let info = locales()
        .into_iter()
        .find(|locale| locale.code == "eo-EO")
        .expect("the folder's locale is listed");
    assert_eq!(info.name, "Esperanto");
    assert!(info.has_user_file);
    assert!(!info.file_error);
    assert!(info.missing > 0, "a new translation lacks most of the keys");
}

/// `merge_missing` fills English keys the file lacks or holds blank from baked locale text where
/// present, else English; never replaces a non-blank value; updates the snapshot (`missing` -> 0,
/// `file_error` false).
#[test]
fn merging_adds_missing_keys_and_never_replaces_existing_ones() {
    let folder = Folder::take();
    let path = folder.write(
        "ja-JP.json",
        r#"{ "_name": "日本語", "tray.language": "手で書いた言語" }"#,
    );

    boot_in(&folder, "ja-JP");
    let added = merge_missing("ja-JP").expect("the file is merged");

    assert!(
        added > 0,
        "a one-key file lacks keys the English file carries"
    );
    let text = fs::read_to_string(&path).expect("the merged file is there");
    let merged = parse_lenient(&text).expect("the merged file is a language file");
    let baked = baked_map("ja-JP");
    assert_eq!(
        merged.get("tray.language").map(String::as_str),
        Some("手で書いた言語"),
        "a value the file held is never replaced"
    );
    assert_eq!(
        merged.get("tray.language.open_folder").map(String::as_str),
        Some("言語フォルダーを開く"),
        "a key the file lacked is filled with the baked language's text, not English"
    );
    assert_eq!(
        merged
            .get("dialog.language.merge_failed")
            .map(String::as_str),
        baked
            .get("dialog.language.merge_failed")
            .map(String::as_str),
        "a key the file lacked is filled from the baked Japanese file"
    );

    // Snapshot already took the merged file, so the missing count is 0.
    let info = locales()
        .into_iter()
        .find(|locale| locale.code == "ja-JP")
        .expect("the baked locale is listed");
    assert_eq!(info.missing, 0);
    assert!(!info.file_error);
}

/// Folder-only language has no baked table: `merge_missing` fills missing keys from English and
/// keeps the user's `_name`; `tr!` then resolves the merged text.
#[test]
fn merging_fills_what_the_baked_language_lacks_from_english() {
    let folder = Folder::take();
    folder.write("eo-EO.json", r#"{ "_name": "Esperanto" }"#);

    boot_in(&folder, "eo-EO");
    merge_missing("eo-EO").expect("the file is merged");

    assert_eq!(resolved(), "eo-EO");
    assert_eq!(
        tr!("tray.language"),
        "Language",
        "the key the folder-only language lacks answers in English"
    );
    let text =
        fs::read_to_string(folder.lang.join("eo-EO.json")).expect("the merged file is there");
    let merged = parse_lenient(&text).expect("the merged file is a language file");
    assert_eq!(
        merged.get("tray.language").map(String::as_str),
        Some("Language"),
        "the merge wrote the English line into the untranslated file"
    );
    assert_eq!(
        merged.get("_name").map(String::as_str),
        Some("Esperanto"),
        "the name the user gave is kept"
    );
}

/// `merge_missing` returns `Err` for an unparseable file and writes nothing (user text preserved).
#[test]
fn merging_refuses_a_file_it_cannot_read() {
    let folder = Folder::take();
    let path = folder.write("ja-JP.json", "{ this is not json");

    boot_in(&folder, "ja-JP");
    let outcome = merge_missing("ja-JP");

    assert!(outcome.is_err());
    assert_eq!(
        fs::read_to_string(&path).expect("the file is still there"),
        "{ this is not json",
        "a refused merge writes nothing at all"
    );
}

/// `use_built_in` renames `<locale>.json` to `<locale>.json.bak` beside it (never deletes), clears
/// the user override from the snapshot immediately, and the baked translation answers again.
#[test]
fn taking_the_built_in_back_sets_the_file_aside() {
    let folder = Folder::take();
    let path = folder.write(
        "ja-JP.json",
        r#"{ "_name": "日本語", "tray.language": "手で書いた言語" }"#,
    );

    boot_in(&folder, "ja-JP");
    assert_eq!(tr!("tray.language"), "手で書いた言語");

    use_built_in("ja-JP").expect("the file is set aside");

    assert!(
        !path.exists(),
        "the override is no longer an active language file"
    );
    assert!(
        folder.lang.join("ja-JP.json.bak").exists(),
        "the file is kept beside itself, not deleted"
    );
    assert_eq!(tr!("tray.language"), "言語");
    let info = locales()
        .into_iter()
        .find(|locale| locale.code == "ja-JP")
        .expect("the baked locale is still listed");
    assert!(!info.has_user_file);
}

/// Parse `super::BAKED`'s text for `code`; panics if `code` is not baked or the text fails to
/// parse.
fn baked_map(code: &str) -> BTreeMap<String, String> {
    let text = super::BAKED
        .iter()
        .find(|(locale, _)| *locale == code)
        .map(|(_, text)| *text)
        .unwrap_or_else(|| panic!("`{code}` is baked into this build"));
    parse_lenient(text).expect("a baked language file parses")
}

/// `set_language` seeds the chosen language's file if absent: the requested code (canonical
/// spelling) or, under `system`, the resolved locale. Seeded content is the baked translation only
/// (no English lines; folder-only language gets `_name` equal to its code), so visible text does
/// not change when the file appears. One file per switched-to language; earlier files stay;
/// in a `system` boot nothing is seeded before a switch; an existing file is never overwritten.
#[test]
fn switching_to_a_language_seeds_its_template_only_for_that_language() {
    let folder = Folder::take();
    boot_in(&folder, "system");
    assert!(
        folder_files().is_empty(),
        "nothing is seeded before a language is chosen"
    );

    set_language("ja-JP");
    assert_eq!(resolved(), "ja-JP");
    assert_eq!(
        tr!("tray.language"),
        "言語",
        "the seeded text is what the UI already showed"
    );
    let seeded = fs::read_to_string(folder.lang.join("ja-JP.json")).expect("ja-JP.json is seeded");
    let ja_map = parse_lenient(&seeded).expect("the seeded file is a language file");
    assert_eq!(
        ja_map,
        baked_map("ja-JP"),
        "the seeded file is the build's own Japanese translation and nothing else — no English \
         lines are copied in"
    );
    let names: Vec<String> = folder_files().into_iter().map(|(code, _)| code).collect();
    assert_eq!(
        names,
        vec!["ja-JP".to_string()],
        "that language and no other"
    );

    set_language("eo-EO");
    assert_eq!(
        resolved(),
        "eo-EO",
        "a code named outright becomes a folder language of its own"
    );
    assert_eq!(
        tr!("tray.language"),
        "Language",
        "a language no build carries answers in English until it is translated"
    );
    let seeded = fs::read_to_string(folder.lang.join("eo-EO.json")).expect("eo-EO.json is seeded");
    let seeded_map = parse_lenient(&seeded).expect("the seeded file is a language file");
    assert_eq!(
        seeded_map,
        map(&[("_name", "eo-EO")]),
        "a language with no baked translation is seeded with `_name` alone"
    );
    let names: Vec<String> = folder_files().into_iter().map(|(code, _)| code).collect();
    assert_eq!(
        names,
        vec!["eo-EO".to_string(), "ja-JP".to_string()],
        "the earlier switch's file stays; the new language is added beside it"
    );
    let listed: Vec<String> = locales().into_iter().map(|locale| locale.code).collect();
    assert!(
        listed.contains(&"eo-EO".to_string()),
        "the seeded language is listed now"
    );
}

/// `boot` seeds the file named outright in `config.ini` (`ja-JP`, or an unknown code `eo-EO` ->
/// `_name` alone), same as a switch; `language = system` (fresh-install default) seeds nothing.
#[test]
fn boot_seeds_the_language_the_config_names_and_not_the_systems() {
    {
        let folder = Folder::take();
        boot_in(&folder, "ja-JP");
        assert!(
            folder.lang.join("ja-JP.json").is_file(),
            "the named language's template is seeded"
        );
        assert_eq!(resolved(), "ja-JP");
    }
    {
        let folder = Folder::take();
        boot_in(&folder, "eo-EO");
        assert!(
            folder.lang.join("eo-EO.json").is_file(),
            "a code named outright is seeded too"
        );
        assert_eq!(resolved(), "eo-EO");
        assert_eq!(tr!("tray.language"), "Language");
        let seeded =
            fs::read_to_string(folder.lang.join("eo-EO.json")).expect("eo-EO.json is seeded");
        let seeded = parse_lenient(&seeded).expect("the seeded file is a language file");
        assert_eq!(seeded, map(&[("_name", "eo-EO")]));
    }
    {
        let folder = Folder::take();
        boot_in(&folder, "system");
        assert!(folder_files().is_empty(), "the default seeds nothing");
    }
}

/// A switch never overwrites an existing user file (seed skipped); user text remains and answers
/// through `tr!`.
#[test]
fn switching_never_overwrites_a_file_the_user_holds() {
    let folder = Folder::take();
    let path = folder.write(
        "ja-JP.json",
        r#"{ "_name": "日本語", "tray.language": "手で書いた言語" }"#,
    );
    boot_in(&folder, "system");

    set_language("ja-JP");

    assert_eq!(resolved(), "ja-JP");
    assert_eq!(tr!("tray.language"), "手で書いた言語");
    assert_eq!(
        fs::read_to_string(&path).expect("the file is still there"),
        r#"{ "_name": "日本語", "tray.language": "手で書いた言語" }"#,
        "a switch leaves the words the user wrote exactly where they were"
    );
}
