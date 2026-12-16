//! What the language chain promises: a user's word wins, a missing one falls through the baked
//! file to English, a broken file answers for nothing rather than for nonsense, and the two writes
//! the tray rows make touch only what they say they touch.
//!
//! Each test builds the locales it needs rather than reading the machine's folder: the snapshot a
//! test thread reads is its own (see the note over `STORE`), and the folder tests take a
//! `ConfigFolderOfItsOwn` so that the `lang` folder they write is one under `%TEMP%` and never the
//! machine's own.

use std::collections::BTreeMap;

use super::*;

fn map(pairs: &[(&str, &str)]) -> BTreeMap<String, String> {
    pairs
        .iter()
        .map(|(key, value)| ((*key).to_string(), (*value).to_string()))
        .collect()
}

fn locale(code: &str, baked: Option<&[(&str, &str)]>, user: Option<&[(&str, &str)]>) -> Locale {
    Locale {
        code: code.to_string(),
        baked: baked.map(map),
        user: user.map(|pairs| UserCopy {
            strings: map(pairs),
            error: None,
        }),
    }
}

/// The user's word beats the baked one, a key the user's file lacks comes from the baked file of
/// the same language, and a key the baked file lacks falls through to English — the chain the
/// stale-file problem is solved by, read as a table.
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

/// A stale user file — one drafted from an older release — needs no rewrite to show the release's
/// new translations: the key it lacks is answered by the baked file of its own language rather
/// than by English.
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

/// A language no build carries — a file dropped into the folder by a translator — is read through
/// the same chain: its own keys, then English for everything it has not translated yet.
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

/// Whatever the layers hold, a locale the table has no file for — and a key no file holds — reads
/// as English rather than as nothing.
#[test]
fn an_unknown_locale_reads_as_english() {
    let locales = vec![
        locale("en-US", Some(&[("a", "A")]), None),
        locale("ja-JP", Some(&[("a", "日本語")]), None),
    ];

    let table = table_for("xx-XX", &locales);

    assert_eq!(table.get("a").map(String::as_str), Some("A"));
}

/// `system` follows Windows: the exact language where a file is that language, the same primary
/// language where only another region's file ships, and English where neither does.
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

/// A setting that names a locale: the file's own spelling where one answers, English where none
/// does — and `system` (or nothing) is not a locale code at all.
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

/// A whitespace-only value in a language file is a key with nothing to say, not a translation of
/// blank: it is left out of the map so the chain falls through to the baked file for it.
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

/// A file that is not JSON, or is JSON but not an object, is refused with a reason the tray's row
/// can show — never silently read as an empty translation.
#[test]
fn a_file_that_is_not_a_language_file_is_an_error() {
    assert!(parse_lenient("{ not json").is_err());
    assert!(parse_lenient("[\"a\"]").is_err());
    assert!(parse_lenient(r#""a string""#).is_err());
}

/// A file an editor wrote with a byte-order mark — UTF-8's, or the UTF-16 "Unicode" Notepad
/// writes — is read rather than answered as unreadable text.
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

/// The placeholder fill is one pass: a value that itself holds braces is inserted as itself and
/// never re-read, and a placeholder no argument names stays as it was written.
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

/// What "missing keys" counts: the English file's keys the user's file does not carry, empty ones
/// included — and nothing at all where there is no user file, or where it could not be read (the
/// row says that instead).
#[test]
fn missing_count_is_what_the_file_lacks() {
    let english = map(&[("_name", "English"), ("a", "A"), ("b", "B"), ("c", "C")]);

    let partial = Locale {
        code: "ja-JP".to_string(),
        baked: None,
        user: Some(UserCopy {
            strings: map(&[("_name", "日本語"), ("a", "あ")]),
            error: None,
        }),
    };
    assert_eq!(missing_count(&partial, Some(&english)), 2);

    let complete = Locale {
        code: "ja-JP".to_string(),
        baked: None,
        user: Some(UserCopy {
            strings: map(&[("_name", "日本語"), ("a", "あ"), ("b", "び"), ("c", "し")]),
            error: None,
        }),
    };
    assert_eq!(missing_count(&complete, Some(&english)), 0);

    let none = locale("ja-JP", None, None);
    assert_eq!(missing_count(&none, Some(&english)), 0);

    let broken = Locale {
        code: "ja-JP".to_string(),
        baked: None,
        user: Some(UserCopy {
            strings: BTreeMap::new(),
            error: Some("not JSON".to_string()),
        }),
    };
    assert_eq!(missing_count(&broken, Some(&english)), 0);
}

/// The names the tray lists a language by: the user's own file first, the baked one where it says
/// none, and the code alone where neither does.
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

/// The drawing face follows the language: the three CJK families Windows itself draws those
/// languages in, and Segoe UI for everything else.
#[test]
fn a_cjk_language_asks_for_its_own_face_and_the_rest_keep_segoe_ui() {
    assert_eq!(preferred_face("ja-JP"), Some("Yu Gothic UI"));
    assert_eq!(preferred_face("zh-Hans-CN"), Some("Microsoft YaHei UI"));
    assert_eq!(preferred_face("ko-KR"), Some("Malgun Gothic"));
    assert_eq!(preferred_face("en-US"), None);
    assert_eq!(preferred_face("fr"), None);
}

/// The folder test setup: a folder of the test's own for this thread, a configuration saved in it,
/// and a snapshot booted from it. The configuration is put back to its default language after
/// each test because `CONFIG` is process-wide while the store is the thread's own.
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

/// Set the `language` setting, boot the snapshot from this thread's folder, and answer with the
/// store in force.
fn boot_in(folder: &Folder, setting: &str) {
    crate::config::commit_config(|config| {
        config.language = setting.to_string();
    });
    boot();
    let _ = folder;
}

/// The folder is read at the boot and answers for the keys it carries, over the baked file of the
/// same language; a template-named file in it is never a language.
#[test]
fn boot_reads_the_folder_over_the_baked_file() {
    let folder = Folder::take();
    folder.write(
        "ja-JP.json",
        r#"{ "_name": "日本語", "tray.language": "ユーザーの言語" }"#,
    );
    folder.write(
        TEMPLATE_FILE,
        r#"{ "_name": "English", "tray.language": "Template" }"#,
    );

    boot_in(&folder, "ja-JP");

    assert_eq!(resolved(), "ja-JP");
    assert_eq!(tr!("tray.language"), "ユーザーの言語");
    // A key the user's file does not carry comes from the baked Japanese file.
    assert_eq!(tr!("tray.language.open_folder"), "言語フォルダーを開く");
    assert!(
        locales().iter().all(|locale| locale.code != "_template"),
        "the template is the app's own and never a listed language"
    );
}

/// A file the folder holds but cannot be parsed answers for nothing — the baked file of its
/// language does — and the row says so rather than reporting a count of missing keys.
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

/// A language the folder adds — one no build carries — is listed and answers its own keys, with
/// English behind everything it has not translated.
#[test]
fn a_language_only_the_folder_has_is_listed_and_answers() {
    let folder = Folder::take();
    folder.write(
        "pt-BR.json",
        r#"{ "_name": "Português", "tray.language": "Idioma" }"#,
    );

    boot_in(&folder, "pt-BR");

    assert_eq!(resolved(), "pt-BR");
    assert_eq!(tr!("tray.language"), "Idioma");
    assert_eq!(tr!("tray.language.open_folder"), "Open Language Folder");
    let info = locales()
        .into_iter()
        .find(|locale| locale.code == "pt-BR")
        .expect("the folder's locale is listed");
    assert_eq!(info.name, "Português");
    assert!(info.has_user_file);
    assert!(!info.file_error);
    assert!(info.missing > 0, "a new translation lacks most of the keys");
}

/// The merge action appends the keys the file lacks — with this build's baked text for the
/// language where there is one, English otherwise — and never replaces a word the file holds.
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
        Some("The language file could not be updated.\n\n{reason}\n\nNothing was changed."),
        "a key the baked language lacks is filled from English"
    );

    // And the row's count falls to nothing at once: the snapshot took what was written.
    let info = locales()
        .into_iter()
        .find(|locale| locale.code == "ja-JP")
        .expect("the baked locale is listed");
    assert_eq!(info.missing, 0);
    assert!(!info.file_error);
}

/// A key with no baked translation at all is filled with the English text, which is the template's
/// own word for word — this build's Japanese file is partial and the merge completes it from
/// English where it stops.
#[test]
fn merging_fills_what_the_baked_language_lacks_from_english() {
    let folder = Folder::take();
    folder.write("ja-JP.json", r#"{ "_name": "日本語" }"#);

    boot_in(&folder, "ja-JP");
    merge_missing("ja-JP").expect("the file is merged");

    // The baked Japanese file does not carry this key; English does.
    assert_eq!(resolved(), "ja-JP");
    assert!(
        tr!("dialog.language.merge_failed").starts_with("The language file could not be updated."),
        "the key the baked Japanese file lacks answers in English"
    );
}

/// A file that is not a language file is refused by the merge rather than written over: its text
/// is the user's, and a merge is not the place to lose it.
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

/// Taking the built-in translation back renames the file beside itself rather than deleting it,
/// and the baked file answers again at once.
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

/// The template is the baked English file, written fresh: a copy of it is what a translator starts
/// `<locale>.json` from, and it is never a file the language list mistakes for a language.
#[test]
fn the_template_is_the_english_file() {
    let folder = Folder::take();
    write_template_into(&folder.lang).expect("the template is written");

    let template =
        fs::read_to_string(folder.lang.join(TEMPLATE_FILE)).expect("the template is there");
    assert_eq!(template, english_text().expect("the build carries English"));
    assert!(folder_files().is_empty(), "the template is not a language");
}
