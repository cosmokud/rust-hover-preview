//! The app's words, and where they come from.
//!
//! **Two layers of one format, read once.** Every word the app shows a user is a key into a JSON
//! file: `lang/<locale>.json` in the tree is *baked* into the binary at build time (see
//! `build.rs::bake_languages`), and `%APPDATA%\rust-hover-preview\lang\<locale>.json` — or the
//! `lang` folder of a portable run, beside `config.ini` — is *the folder layer*, the copy a user
//! may edit or add without rebuilding anything. A lookup walks the layers per key and stops at the
//! first that has the text:
//!
//! 1. the folder's file for the locale in force,
//! 2. the baked file for that locale,
//! 3. the baked English file,
//! 4. the key itself, which is never blank and names exactly what is missing.
//!
//! **Why the baked file sits between the folder and English.** A folder file drafted from an older
//! release lacks every key a later release added, and a lookup that fell straight from it to
//! English would show English for those keys even where this build's baked translation of that
//! language has them. Read through the chain, the same file keeps every word its author wrote and
//! still gains the release's new ones — *the same result the merge that used to be done by rewriting
//! the file gives, without the write*. A file on disk is therefore never rewritten on a read: the
//! user may be holding it open in an editor, and [the configuration's own rule] the config file
//! already follows is that a read writes nothing. Three things write in the folder: **switching to
//! a language** seeds that language's own `<locale>.json` when the folder has none for it (one file
//! per language actually chosen, never every language at once, never over a file that is there —
//! see [`seed_template`]), and two tray rows act on a file only when pressed: `Add Missing Keys to
//! File`, which appends the keys the file lacks and touches nothing it holds, and `Use Built-in
//! Translation`, which renames the file to `.json.bak`.
//!
//! **Read once, at the start.** The folder is listed and its files parsed once in [`boot`], and
//! what the run uses is a snapshot of that: an edit made to a file in the folder while the app is
//! running takes effect at the next start, not at the next menu. The one thing that does change
//! the language under a running app is the `language` setting itself, which [`set_language`]
//! resolves again out of the snapshot already in hand — no file is read to answer it.
//!
//! **A folder file is the user's, so it can be wrong.** One that will not parse, or holds a value
//! that is not a string, or an empty string, answers for nothing: the chain falls through to the
//! baked file exactly as it would for a key the file never carried, and the language's row in the
//! tray says the file could not be read so the mistake is visible rather than silent. Baked files
//! are held to the other rule: one that will not parse fails the build.
//!
//! **Every key is a compile-time fact.** `KEYS` is generated from the baked English file, and
//! [`tr!`] and [`trf!`] pass their literal through [`checked`], a `const fn` that fails to
//! evaluate for a key no file carries. A typo in a key is a build error, not a label that shows
//! its own name.

use std::collections::BTreeMap;
use std::fs;
use std::path::PathBuf;
use std::sync::OnceLock;
#[cfg(not(test))]
use std::sync::RwLock;

#[cfg(not(test))]
use once_cell::sync::Lazy;

use crate::config::config::AppConfig;

// The tables `build.rs::bake_languages` wrote: every baked locale's JSON text, and the keys
// the baked English file carries (which is what `checked` compares a `tr!` key against).
include!(concat!(env!("OUT_DIR"), "/lang_baked.rs"));

/// The locale every lookup ends at: the one language a build always carries, and the one a
/// missing translation of any other falls back to.
pub(crate) const ENGLISH: &str = "en-US";

/// The `language` setting's own word for "whatever Windows itself speaks", which is what a fresh
/// installation asks for (see `AppConfig::language`).
pub(crate) const SYSTEM: &str = "system";

/// The suffix a language file's name carries.
const EXTENSION: &str = "json";

/// The name key every language file carries: what the language is listed under, in its own script
/// (`日本語` beside `ja-JP`), never translated.
const NAME_KEY: &str = "_name";

/// The locale code a `language` setting names, in the spelling an existing locale already uses
/// (`ja-jp` → `ja-JP`) — or the setting trimmed, where no loaded locale answers to it yet (the
/// `id-ID` a hand-edited `config.ini` names before any file exists for it). `None` for `system`
/// and for a value that is not a locale code, which is no name a file could carry.
fn chosen_code(setting: &str, locales: &[Locale]) -> Option<String> {
    if is_system(setting) {
        return None;
    }
    let wanted = setting.trim();
    if wanted.is_empty() {
        return None;
    }
    if let Some(existing) = locales
        .iter()
        .find(|locale| locale.code.eq_ignore_ascii_case(wanted))
    {
        return Some(existing.code.clone());
    }
    is_locale_code(wanted).then(|| wanted.to_string())
}

/// Whether a `language` setting names a locale outright rather than asking for the machine's own
/// (see [`SYSTEM`]). The one thing [`boot`] checks before seeding: a `system` default is where a
/// fresh installation starts rather than a language the user chose, so it seeds nothing.
fn is_system(setting: &str) -> bool {
    let setting = setting.trim();
    setting.is_empty() || setting.eq_ignore_ascii_case(SYSTEM)
}

/// Whether `key` is one the baked English file carries — evaluated at compile time by `tr!` and
/// `trf!`, so a key that is no key is a build error rather than a label that reads as its own
/// identifier.
pub(crate) const fn checked(key: &'static str) -> &'static str {
    let mut i = 0;
    while i < KEYS.len() {
        if const_text_eq(KEYS[i], key) {
            return key;
        }
        i += 1;
    }
    panic!("lang::tr!: the key is not in lang/en-US.json (a typo, or a string added to the code before the file)");
}

/// Byte-wise comparison of two strings that may be used in a `const` context.
const fn const_text_eq(a: &str, b: &str) -> bool {
    let (a, b) = (a.as_bytes(), b.as_bytes());
    if a.len() != b.len() {
        return false;
    }
    let mut i = 0;
    while i < a.len() {
        if a[i] != b[i] {
            return false;
        }
        i += 1;
    }
    true
}

/// One translated string, by the key `lang/en-US.json` writes it under. The key is checked at
/// compile time; a key no file carries does not build.
macro_rules! tr {
    ($key:literal) => {
        $crate::lang::translate(const { $crate::lang::checked($key) })
    };
}

/// One translated string with its `{name}` placeholders filled: `trf!("tray.timing.delay", count
/// => 300)` for a value written `"Hover Delay: {count} ms"`. The replaced text is the caller's
/// and is never itself read for placeholders.
macro_rules! trf {
    ($key:literal $(, $name:ident => $value:expr)* $(,)?) => {{
        $crate::lang::translate_with(
            const { $crate::lang::checked($key) },
            &[$(( stringify!($name), ::std::convert::AsRef::<str>::as_ref(&$value) )),*],
        )
    }};
}

pub(crate) use tr;
pub(crate) use trf;

/// One language this run knows: a locale code, its baked text where the build carries one, and
/// the user's file from the folder where there is one.
struct Locale {
    code: String,
    /// The language's own `_name`, baked beside its code by `build.rs` so the language menu can
    /// list every language without parsing every translation up front.
    baked_name: Option<String>,
    /// The baked file's JSON text, parsed into `baked` only when a table or a count needs it.
    baked_json: Option<&'static str>,
    /// The parsed baked table, built on first use (or pre-set by a test that builds one directly).
    baked: OnceLock<Option<BTreeMap<String, String>>>,
    user: Option<UserCopy>,
}

impl Locale {
    fn from_baked(code: &str, json: &'static str) -> Self {
        Self {
            code: code.to_string(),
            baked_name: baked_name_of(code).map(str::to_string),
            baked_json: Some(json),
            baked: OnceLock::new(),
            user: None,
        }
    }

    fn folder_only(code: String, user: Option<UserCopy>) -> Self {
        Self {
            code,
            baked_name: None,
            baked_json: None,
            baked: OnceLock::new(),
            user,
        }
    }

    /// The baked table of this locale, parsed the first time a lookup or a count asks for it.
    fn baked_map(&self) -> Option<&BTreeMap<String, String>> {
        self.baked
            .get_or_init(|| match self.baked_json {
                Some(json) => {
                    #[cfg(test)]
                    note_baked_table_parsed(&self.code);
                    parse_lenient(json).ok()
                }
                None => None,
            })
            .as_ref()
    }

    #[cfg(test)]
    fn with_baked_map(
        code: &str,
        baked: Option<BTreeMap<String, String>>,
        user: Option<UserCopy>,
    ) -> Self {
        let baked_name = baked.as_ref().and_then(|map| map.get(NAME_KEY)).cloned();
        let table = OnceLock::new();
        let _ = table.set(baked);
        Self {
            code: code.to_string(),
            baked_name,
            baked_json: None,
            baked: table,
            user,
        }
    }
}

/// The name `build.rs` baked beside a locale's code, or nothing where the build carries no file
/// for it.
fn baked_name_of(code: &str) -> Option<&'static str> {
    BAKED_NAMES
        .iter()
        .find(|(locale, _)| *locale == code)
        .map(|(_, name)| *name)
}

#[cfg(test)]
thread_local! {
    /// The baked tables this test thread has parsed, so a test can say that listing the languages
    /// or switching to one parses only what it needs.
    static PARSED_BAKED: std::cell::RefCell<Vec<String>> =
        const { std::cell::RefCell::new(Vec::new()) };
}

#[cfg(test)]
fn note_baked_table_parsed(code: &str) {
    PARSED_BAKED.with(|parsed| parsed.borrow_mut().push(code.to_string()));
}

#[cfg(test)]
fn parsed_baked_codes() -> Vec<String> {
    PARSED_BAKED.with(|parsed| parsed.borrow().clone())
}

/// What the folder's file for one locale came to: the text it answers with (empty where it could
/// not be read) and the error a parse or read left, which the tray row reports.
struct UserCopy {
    strings: BTreeMap<String, String>,
    error: Option<String>,
}

/// The snapshot a run uses: the languages loaded at the start, the setting in force, the locale
/// that setting resolved to, and the merged table lookups read.
struct Store {
    locales: Vec<Locale>,
    /// The machine's own UI language, read once at the start; empty where it could not be read.
    system_locale: String,
    /// The `language` setting's value: `system` or a locale code.
    setting: String,
    /// The locale the setting resolved to: the code whose text is in force.
    resolved: String,
    /// The effective table for `resolved`: English, then the baked locale, then the user's file,
    /// each laid over the last.
    table: BTreeMap<String, String>,
}

/// The run's snapshot. The default value — what a test that never called [`boot`] reads — is the
/// baked English file alone: no folder is listed and the machine's own language is not asked, so
/// a test build never reaches the machine's `%APPDATA%` and never answers for whoever runs it.
///
/// **A test thread has the snapshot of its own.** Tests run beside each other in one process, and
/// one that boots a language to read a Japanese label would otherwise be answered by — and answer
/// for — every other test's labels at the same moment: a tray test would fail on whichever
/// assertion the language test happened to be standing in. The thread's own store keeps a language
/// test to itself, the way the folder guard keeps a test's `config.ini` to itself.
#[cfg(not(test))]
static STORE: Lazy<RwLock<Store>> = Lazy::new(|| RwLock::new(Store::default()));

#[cfg(test)]
thread_local! {
    static STORE: std::cell::RefCell<Store> = std::cell::RefCell::new(Store::default());
}

impl Default for Store {
    fn default() -> Self {
        let locales: Vec<Locale> = BAKED
            .iter()
            .map(|(code, json)| Locale::from_baked(code, json))
            .collect();
        let resolved = ENGLISH.to_string();
        let table = table_for(&resolved, &locales);
        Self {
            locales,
            system_locale: String::new(),
            setting: SYSTEM.to_string(),
            resolved,
            table,
        }
    }
}

impl Store {
    fn new(locales: Vec<Locale>, system_locale: String, setting: &str) -> Self {
        let resolved = resolve(setting, &locales, &system_locale);
        let table = table_for(&resolved, &locales);
        Self {
            locales,
            system_locale,
            setting: setting.to_string(),
            resolved,
            table,
        }
    }
}

/// Read the languages the build carries and the folder holds, ask Windows what language it speaks,
/// and resolve `config.ini`'s `language` against both. Call once, at the start of a run, before
/// anything that draws a word of the UI: the folder is read here and not again, which is what
/// makes an edit to a language file wait for the next start.
///
/// A `config.ini` that names a locale outright — `language = ja-JP`, the hand-edited road into a
/// language — leaves that locale's file in the folder when the folder has none for it, the same
/// file a switch in the tray seeds (see [`seed_template`]). `system`, where a fresh installation
/// starts, seeds nothing: the default is not a language the user chose.
pub(crate) fn boot() {
    let setting = crate::config::snapshot().language;
    let locales = load_all();
    let system_locale = os_ui_locale();
    let store = Store::new(locales, system_locale, &setting);
    with_store_mut(|held| *held = store);

    // A `config.ini` naming a locale outright seeds that locale's file — the file a hand-edit to a
    // language is answered with, the same one a switch in the tray seeds. `system`, where a fresh
    // installation starts, seeds nothing: the default is not a language the user chose.
    let to_seed = with_store(|store| chosen_code(&store.setting, &store.locales));
    if let Some(code) = to_seed {
        let _ = seed_template(&code);
    }
}

/// The folder every language file of the user's lives in: `lang` beside `config.ini`, which is the
/// roaming profile's copy or a portable run's own folder (see `AppConfig::lang_dir`).
pub(crate) fn dir() -> Option<PathBuf> {
    AppConfig::lang_dir()
}

/// Make sure the folder exists, so that dropping a language file into it is dropping a file into a
/// path the app can name rather than making one.
pub(crate) fn ensure_folder() {
    if let Some(dir) = dir() {
        let _ = fs::create_dir_all(dir);
    }
}

/// The face a window of this app draws its own words in, for the language in force.
///
/// Segoe UI carries no CJK glyphs, so a Japanese, Chinese or Korean UI is given the face Windows
/// itself draws those languages in — Yu Gothic UI, Microsoft YaHei UI, Malgun Gothic — where the
/// machine has it; where it does not, Segoe UI stays and GDI's own font linking draws the glyphs
/// through the fallback fonts Windows keeps for them. A Latin-script language keeps Segoe UI: it
/// is the face every window of this app has always worn.
pub(crate) fn ui_face() -> &'static str {
    let locale = resolved();
    match preferred_face(&locale) {
        Some(face) if face_available(face) => face,
        _ => DEFAULT_FACE,
    }
}

/// The face every Latin-script language is drawn in, and the one a machine without the preferred
/// face of a CJK language falls back to.
const DEFAULT_FACE: &str = "Segoe UI";

/// The face a language prefers, by its primary subtag — the same pairing Windows makes for its own
/// windows: `ja-JP` is drawn in Yu Gothic UI, `zh-Hans-CN` in Microsoft YaHei UI, `ko-KR` in
/// Malgun Gothic. Anything else answers nothing and keeps `DEFAULT_FACE`.
fn preferred_face(locale: &str) -> Option<&'static str> {
    let primary = locale
        .split(['-', '_'])
        .next()
        .unwrap_or(locale)
        .to_ascii_lowercase();
    match primary.as_str() {
        "ja" => Some("Yu Gothic UI"),
        "zh" => Some("Microsoft YaHei UI"),
        "ko" => Some("Malgun Gothic"),
        _ => None,
    }
}

/// Whether this machine has a face, asked of GDI once per face for the life of the run: a window's
/// fonts are made again when it is painted, so the question is answered out of a table after the
/// first time rather than enumerating families under every label.
fn face_available(face: &'static str) -> bool {
    use std::collections::HashMap;
    use std::sync::{Mutex, OnceLock};

    static AVAILABLE: OnceLock<Mutex<HashMap<&'static str, bool>>> = OnceLock::new();
    let table = AVAILABLE.get_or_init(|| Mutex::new(HashMap::new()));
    let mut table = table
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    *table.entry(face).or_insert_with(|| face_installed(face))
}

/// Ask GDI whether a family is installed: an enumeration of `lfFaceName` that calls back once per
/// matching face, stopped at the first — the callback's answer of zero.
#[cfg(windows)]
fn face_installed(face: &str) -> bool {
    use windows::Win32::Foundation::{HWND, LPARAM};
    use windows::Win32::Graphics::Gdi::{
        EnumFontFamiliesExW, GetDC, ReleaseDC, DEFAULT_CHARSET, LOGFONTW, TEXTMETRICW,
    };

    unsafe extern "system" fn found(
        _font: *const LOGFONTW,
        _metric: *const TEXTMETRICW,
        _kind: u32,
        lparam: LPARAM,
    ) -> i32 {
        // Safety: `lparam` is the `&mut bool` the enumeration below was handed, alive for the
        // whole call `EnumFontFamiliesExW` makes here.
        unsafe { *(lparam.0 as *mut bool) = true };
        0
    }

    let mut logfont = LOGFONTW {
        lfCharSet: DEFAULT_CHARSET,
        ..Default::default()
    };
    for (slot, unit) in logfont.lfFaceName.iter_mut().zip(face.encode_utf16()) {
        *slot = unit;
    }

    let dc = unsafe { GetDC(HWND::default()) };
    if dc.is_invalid() {
        return false;
    }
    let mut found_any = false;
    let _ = unsafe {
        EnumFontFamiliesExW(
            dc,
            &logfont,
            Some(found),
            LPARAM(&mut found_any as *mut bool as isize),
            0,
        )
    };
    let _ = unsafe { ReleaseDC(HWND::default(), dc) };
    found_any
}

#[cfg(not(windows))]
fn face_installed(_face: &str) -> bool {
    false
}

/// The locale whose text is in force right now.
pub(crate) fn resolved() -> String {
    with_store(|store| store.resolved.clone())
}

/// The `language` setting's value as this run last resolved it.
pub(crate) fn setting() -> String {
    with_store(|store| store.setting.clone())
}

/// One language as the tray lists it.
pub(crate) struct LocaleInfo {
    /// The locale code as the file is named (`ja-JP`), which is also what `config.ini` writes.
    pub code: String,
    /// The name the language calls itself in its own file (`日本語`).
    pub name: String,
    /// Whether the folder holds a file of this locale.
    pub has_user_file: bool,
    /// Whether that file could not be read as a language file at all.
    pub file_error: bool,
    /// How many keys of the English file the user's file does not carry (or carries empty).
    /// Zero when there is no file to be missing them, or when the file could not be read — the
    /// row says that mistake instead.
    pub missing: usize,
}

/// Every language the run knows: baked ones and folder ones alike, English first and the rest by
/// code. This is the list the tray's `Language` submenu shows, and it is what the settled snapshot
/// holds — a file dropped into the folder while the app runs appears after the next start.
pub(crate) fn locales() -> Vec<LocaleInfo> {
    with_store(|store| {
        let english = english_of(&store.locales);
        store
            .locales
            .iter()
            .map(|locale| LocaleInfo {
                code: locale.code.clone(),
                name: display_name(locale),
                has_user_file: locale.user.is_some(),
                file_error: locale
                    .user
                    .as_ref()
                    .is_some_and(|user| user.error.is_some()),
                missing: missing_count(locale, english.as_ref()),
            })
            .collect()
    })
}

/// The display name of the locale `system` resolves to, for the first row of the Language submenu —
/// `System Default (日本語)`. The parenthetical names what the choice would actually show.
pub(crate) fn system_default_name() -> String {
    with_store(|store| {
        let code = resolve_system(&store.locales, &store.system_locale);
        store
            .locales
            .iter()
            .find(|locale| locale.code == code)
            .map(display_name)
            .unwrap_or(code)
    })
}

/// Resolve `setting` again out of the snapshot in hand — no file is read — and make it the locale
/// in force. Called when the tray writes the `language` row, which is the one change to the
/// language that applies at once: everything drawn from here on answers in the new text, and
/// anything already on screen keeps what it composed until it is drawn again.
///
/// **The language just chosen is seeded into the folder if it has no file there yet** — one
/// `<locale>.json` per language the user has actually switched to, left beside the ones earlier
/// switches seeded and never overwriting a file already there (see [`seed_template`]).
pub(crate) fn set_language(setting: &str) {
    let moved = with_store_mut(|store| {
        if store.setting == setting {
            return false;
        }
        store.setting = setting.to_string();
        let resolved = resolve(setting, &store.locales, &store.system_locale);
        let table = table_for(&resolved, &store.locales);
        store.resolved = resolved;
        store.table = table;
        true
    });
    if !moved {
        return;
    }

    // The language just chosen: the code the setting names outright — `id-ID` included, before any
    // file for it exists — or, under `system`, the locale the machine's own language resolved to.
    let to_seed = with_store(|store| {
        chosen_code(&store.setting, &store.locales)
            .or_else(|| is_system(&store.setting).then(|| store.resolved.clone()))
    });
    if let Some(code) = to_seed {
        let _ = seed_template(&code);
    }
}

/// Resolve `config.ini`'s value again where it was edited outside the tray — the menu reads the
/// file afresh on every opening, and a hand-written `language` line reaches the text here. A
/// setting that did not move answers at once and rebuilds nothing.
pub(crate) fn sync_to(setting: &str) {
    if with_store(|store| store.setting != setting) {
        set_language(setting);
    }
}

/// The words for `key` in the locale in force — or the baked English text where the locale lacks
/// it, or the key itself where even English does. The key is checked at compile time; see [`tr!`].
pub(crate) fn translate(key: &'static str) -> String {
    with_store(|store| {
        store
            .table
            .get(key)
            .cloned()
            .unwrap_or_else(|| key.to_string())
    })
}

/// [`tr`] with the template's `{name}` placeholders filled from `args`. A placeholder no argument
/// names is left as it was written, which is how a dropped value shows itself rather than
/// vanishing; `tests/language_files.rs` holds every baked translation's placeholders to the
/// English set, so a dropped one does not reach a release.
pub(crate) fn translate_with(key: &'static str, args: &[(&str, &str)]) -> String {
    fill(&translate(key), args)
}

/// One template with its `{name}` placeholders replaced. A single pass, and the replaced text is
/// never read again for placeholders — a value that happens to hold braces stands as itself.
pub(crate) fn fill(template: &str, args: &[(&str, &str)]) -> String {
    let mut out = String::with_capacity(template.len());
    let mut rest = template;

    while let Some(open) = rest.find('{') {
        out.push_str(&rest[..open]);
        let after = &rest[open + 1..];
        match after.find('}') {
            Some(close) => {
                let name = &after[..close];
                match args.iter().find(|(candidate, _)| *candidate == name) {
                    Some((_, value)) => out.push_str(value),
                    None => {
                        out.push('{');
                        out.push_str(name);
                        out.push('}');
                    }
                }
                rest = &after[close + 1..];
            }
            None => {
                out.push_str(&rest[open..]);
                rest = "";
            }
        }
    }

    out.push_str(rest);
    out
}

/// What `Open Language Folder` does: make the folder, seed the language in force's own
/// `<locale>.json` when the folder has none for it — the same file a switch seeds — and open the
/// folder in Explorer, for the user to translate that file or drop another in beside it.
pub(crate) fn open_folder() -> Result<(), String> {
    let dir = dir().ok_or_else(|| "the app's own folder could not be found".to_string())?;
    fs::create_dir_all(&dir)
        .map_err(|error| format!("the language folder could not be made: {error}"))?;

    let to_seed = with_store(|store| {
        chosen_code(&store.setting, &store.locales).unwrap_or_else(|| store.resolved.clone())
    });
    seed_template(&to_seed)?;

    if crate::app::hand_off::open(&crate::paths::plain_path(&dir), None) {
        Ok(())
    } else {
        Err("the folder could not be opened in Explorer".to_string())
    }
}

/// Leave the folder's file for `locale` there, if it has none yet: the file a translator edits,
/// holding the words the UI already shows for that language so that switching to it shows nothing
/// different the moment the file appears.
///
/// **Only the build's own translation is written** — the baked file's own keys and words, and its
/// baked `_name`; a language this build carries no translation for gets `_name` alone (the code,
/// to be replaced with the language's own name). English is never copied in: a key the file leaves
/// out is answered by the baked file of that language, then by the baked English file (the chain
/// above), so writing English lines here would freeze an untranslated word into the user's file
/// where the chain already answers with this release's own text. A file that wants the English
/// lines spelled out can have them appended by the tray's **Add Missing Keys to File** row, which
/// writes only on an explicit press.
///
/// The file is written once, for the language the user switched to and for no other: the folder
/// accumulates one file per language actually used, never every language at once.
///
/// **A file that is already there is never written over** — not by a switch back to a language
/// seeded before, and not when the file on disk is one the app cannot read: what the file holds is
/// the user's own work, whatever shape it is in. Answers `true` when a file was written, `false`
/// when one already stood there (or there is no folder to write into).
pub(crate) fn seed_template(locale: &str) -> Result<bool, String> {
    let Some(dir) = dir() else {
        return Ok(false);
    };
    let wanted = locale.trim();
    if !is_locale_code(wanted) {
        return Ok(false);
    }

    let (code, map) = with_store(|store| {
        let existing = store
            .locales
            .iter()
            .find(|entry| entry.code.eq_ignore_ascii_case(wanted));
        let code = existing
            .map(|entry| entry.code.clone())
            .unwrap_or_else(|| wanted.to_string());
        let mut map: BTreeMap<String, String> = BTreeMap::new();
        let mut name = code.clone();
        if let Some(baked) = existing.and_then(|entry| entry.baked_map()) {
            for (key, value) in baked {
                if !key.starts_with('_') {
                    map.insert(key.clone(), value.clone());
                }
            }
            if let Some(baked_name) = baked.get(NAME_KEY).map(|name| name.trim()) {
                if !baked_name.is_empty() {
                    name = baked_name.to_string();
                }
            }
        }
        map.insert(NAME_KEY.to_string(), name);
        (code, map)
    });

    let path = dir.join(format!("{code}.{EXTENSION}"));
    if path.exists() {
        return Ok(false);
    }
    fs::create_dir_all(&dir)
        .map_err(|error| format!("the language folder could not be made: {error}"))?;

    let mut text = serde_json::to_string_pretty(&map)
        .map_err(|error| format!("the language file could not be written out: {error}"))?;
    text.push('\n');
    write_atomically(&path, text.as_bytes())?;

    // The snapshot takes the file just written, so the language's row in the tray says the file is
    // there now — its merge count is the keys the seeded file leaves out (nothing where the baked
    // translation is complete) and **Use Built-in Translation** is offered. A locale that was no
    // language at all before the seed (a code named outright in `config.ini`) joins the list as a
    // folder language of its own, in the place the list keeps languages, and the setting is
    // resolved again so it answers as itself. What the file holds is what the chain already
    // answered with, so nothing on screen changes language under the user.
    with_store_mut(|store| {
        match store
            .locales
            .iter_mut()
            .find(|entry| entry.code.eq_ignore_ascii_case(&code))
        {
            Some(entry) => {
                if entry.user.is_none() {
                    entry.user = Some(UserCopy {
                        strings: map,
                        error: None,
                    });
                }
            }
            None => store.locales.push(Locale::folder_only(
                code.clone(),
                Some(UserCopy {
                    strings: map,
                    error: None,
                }),
            )),
        }
        sort_locales(&mut store.locales);
        let resolved = resolve(&store.setting, &store.locales, &store.system_locale);
        store.resolved = resolved;
        let table = table_for(&store.resolved, &store.locales);
        store.table = table;
    });

    Ok(true)
}

/// Append the keys `locale`'s user file lacks — from the folder's file as it stands on disk right
/// now, not from the snapshot, so an edit made since the start is never written over — and never
/// replace a value it holds. What a filled key is given is the best text this build has for it:
/// the baked file of that language where it carries one, and the English text otherwise, so the
/// file gains this release's built-in translation rather than its English words.
///
/// The file is rewritten whole, pretty-printed and key-sorted, through a temporary beside it
/// renamed into place — the same write the app's own configuration makes, so a write cut short
/// leaves the file that was there. Answers with how many keys were added; a file that will not
/// parse is refused rather than written over, because its text is the user's and a merge is not
/// the place to lose it.
pub(crate) fn merge_missing(locale: &str) -> Result<usize, String> {
    let dir = dir().ok_or_else(|| "the app's own folder could not be found".to_string())?;
    let code = with_store(|store| {
        store
            .locales
            .iter()
            .find(|entry| entry.code.eq_ignore_ascii_case(locale))
            .map(|entry| entry.code.clone())
    })
    .ok_or_else(|| format!("no language named `{locale}`"))?;
    let path = dir.join(format!("{code}.{EXTENSION}"));

    let bytes = fs::read(&path).map_err(|error| format!("{}: {error}", path.display()))?;
    let text =
        decode_text(&bytes).ok_or_else(|| "the file is not UTF-8 or UTF-16 text".to_string())?;
    let mut merged = parse_lenient(&text)
        .map_err(|error| format!("the file is not a language file: {error}"))?;

    let (baked_name, fill) = {
        with_store(|store| {
            let entry = store
                .locales
                .iter()
                .find(|entry| entry.code == code)
                .expect("the code was read out of the same list");
            // The best text this build has: the baked file of the language over the English one.
            let mut fill = english_of(&store.locales).unwrap_or_default();
            let baked_name = if let Some(baked) = entry.baked_map() {
                fill.extend(baked.clone());
                baked.get(NAME_KEY).cloned()
            } else {
                None
            };
            (baked_name, fill)
        })
    };

    let mut added = 0usize;
    for (key, value) in &fill {
        if key.starts_with('_') {
            continue;
        }
        if merged.get(key).is_none_or(|held| held.trim().is_empty()) {
            merged.insert(key.clone(), value.clone());
            added += 1;
        }
    }

    // The language's own name, where the file never said one: a file that is listed under its
    // code alone is a language called `xx-XX`, which is what a fresh translation starts as.
    if merged
        .get(NAME_KEY)
        .is_none_or(|name| name.trim().is_empty())
    {
        merged.insert(
            NAME_KEY.to_string(),
            baked_name.unwrap_or_else(|| code.clone()),
        );
    }

    let mut text = serde_json::to_string_pretty(&merged)
        .map_err(|error| format!("the merged file could not be written out: {error}"))?;
    text.push('\n');
    write_atomically(&path, text.as_bytes())?;

    // The snapshot takes what was just written, so the row's count falls to nothing now rather
    // than at the next start — and what the file gained is what the chain already answered with,
    // so nothing on screen changes language under the user.
    with_store_mut(|store| {
        if let Some(entry) = store.locales.iter_mut().find(|entry| entry.code == code) {
            entry.user = Some(UserCopy {
                strings: merged,
                error: None,
            });
        }
        let table = table_for(&store.resolved, &store.locales);
        store.table = table;
    });

    Ok(added)
}

/// Take a locale's user file out of the way by renaming it beside itself — `<locale>.json.bak` —
/// so the built-in translation answers again for every key, and a file the user paid for is kept
/// rather than deleted. The snapshot forgets the override at once; the file is a plain rename, so
/// the folder has it back by renaming it again.
pub(crate) fn use_built_in(locale: &str) -> Result<(), String> {
    let dir = dir().ok_or_else(|| "the app's own folder could not be found".to_string())?;
    let code = with_store(|store| {
        store
            .locales
            .iter()
            .find(|entry| entry.code.eq_ignore_ascii_case(locale))
            .map(|entry| entry.code.clone())
    })
    .ok_or_else(|| format!("no language named `{locale}`"))?;
    let path = dir.join(format!("{code}.{EXTENSION}"));
    let aside = dir.join(format!("{code}.{EXTENSION}.bak"));

    if path.exists() {
        fs::rename(&path, &aside).map_err(|error| format!("{}: {error}", path.display()))?;
    }

    with_store_mut(|store| {
        if let Some(entry) = store.locales.iter_mut().find(|entry| entry.code == code) {
            entry.user = None;
        }
        let table = table_for(&store.resolved, &store.locales);
        store.table = table;
    });

    Ok(())
}

/// Every locale as this start loads it: the baked ones first, then the folder's files folded into
/// them — a folder file for a baked locale is that locale's user copy, and one for a locale no
/// build carries is a language of its own (a translation added without a rebuild).
fn load_all() -> Vec<Locale> {
    let mut locales: Vec<Locale> = BAKED
        .iter()
        .map(|(code, json)| Locale::from_baked(code, json))
        .collect();

    for (code, path) in folder_files() {
        match locales
            .iter_mut()
            .find(|locale| locale.code.eq_ignore_ascii_case(&code))
        {
            Some(existing) => existing.user = Some(read_user_file(&path)),
            None => locales.push(Locale::folder_only(code, Some(read_user_file(&path)))),
        }
    }

    sort_locales(&mut locales);
    locales
}

/// The order the language list is kept in: English first, then the rest by code in a case-folded
/// order so `de-AT` sorts beside `de-DE` whatever case its region was written in, and a tie falls
/// back to the exact spelling.
fn sort_locales(locales: &mut [Locale]) {
    locales.sort_by(|a, b| {
        let english_first = b
            .code
            .eq_ignore_ascii_case(ENGLISH)
            .cmp(&a.code.eq_ignore_ascii_case(ENGLISH));
        english_first
            .then_with(|| a.code.to_lowercase().cmp(&b.code.to_lowercase()))
            .then_with(|| a.code.cmp(&b.code))
    });
}

/// The `*.json` files of the language folder, by locale code: `_`-prefixed files (the app's own —
/// an editor's draft, a `_template.json` an earlier build left behind) are never languages, and a
/// name that is not a locale code is left alone rather than guessed at.
fn folder_files() -> Vec<(String, PathBuf)> {
    let Some(dir) = dir() else {
        return Vec::new();
    };
    let Ok(entries) = fs::read_dir(&dir) else {
        return Vec::new();
    };

    let mut files: Vec<(String, PathBuf)> = entries
        .flatten()
        .filter(|entry| {
            entry
                .file_type()
                .map(|kind| kind.is_file())
                .unwrap_or(false)
        })
        .filter_map(|entry| {
            let path = entry.path();
            let extension = path.extension().and_then(|value| value.to_str())?;
            if !extension.eq_ignore_ascii_case(EXTENSION) {
                return None;
            }
            let stem = path.file_stem().and_then(|value| value.to_str())?;
            if stem.starts_with('_') || !is_locale_code(stem) {
                return None;
            }
            Some((stem.to_string(), path))
        })
        .collect();
    files.sort_by_key(|file| file.0.to_lowercase());
    files
}

/// Whether a file stem is a locale code rather than a name: two or three letters, then zero or
/// more alphanumeric subtags of two to eight characters joined by hyphens — `ja-JP`, `en-US`,
/// `zh-Hans-CN`. The same shape `build.rs` holds a baked file's name to, which is the shape
/// Windows names a UI language in and the shape `language` in `config.ini` is written in.
fn is_locale_code(code: &str) -> bool {
    let mut parts = code.split('-');
    let Some(first) = parts.next() else {
        return false;
    };
    if !(2..=3).contains(&first.len()) || !first.bytes().all(|byte| byte.is_ascii_alphabetic()) {
        return false;
    }
    parts.all(|part| {
        (2..=8).contains(&part.len()) && part.bytes().all(|byte| byte.is_ascii_alphanumeric())
    })
}

/// One file of the folder, read the way a user's file is read: bytes decoded from UTF-8 or from
/// the UTF-16 a Windows editor writes, then a JSON object whose string entries are kept and whose
/// other entries are as good as absent — an empty text or a number answers for nothing, so the
/// chain simply falls through to the baked file for that key.
fn read_user_file(path: &PathBuf) -> UserCopy {
    let bytes = match fs::read(path) {
        Ok(bytes) => bytes,
        Err(error) => {
            return UserCopy {
                strings: BTreeMap::new(),
                error: Some(error.to_string()),
            }
        }
    };
    let Some(text) = decode_text(&bytes) else {
        return UserCopy {
            strings: BTreeMap::new(),
            error: Some("the file is not UTF-8 or UTF-16 text".to_string()),
        };
    };

    match parse_lenient(&text) {
        Ok(strings) => UserCopy {
            strings,
            error: None,
        },
        Err(error) => UserCopy {
            strings: BTreeMap::new(),
            error: Some(error),
        },
    }
}

/// The bytes of a language file as text: UTF-8, with or without its byte-order mark, or the
/// UTF-16 a Windows editor can write ("Unicode" in Notepad), whose mark says which end is which.
/// `None` for bytes that are neither.
fn decode_text(bytes: &[u8]) -> Option<String> {
    if bytes.starts_with(&[0xEF, 0xBB, 0xBF]) {
        return String::from_utf8(bytes[3..].to_vec()).ok();
    }
    let utf16 = if bytes.starts_with(&[0xFF, 0xFE]) {
        Some(true)
    } else if bytes.starts_with(&[0xFE, 0xFF]) {
        Some(false)
    } else {
        None
    };
    if let Some(little_endian) = utf16 {
        let body = &bytes[2..];
        if !body.len().is_multiple_of(2) {
            return None;
        }
        let units: Vec<u16> = body
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| {
                if little_endian {
                    u16::from_le_bytes(*pair)
                } else {
                    u16::from_be_bytes(*pair)
                }
            })
            .collect();
        return String::from_utf16(&units).ok();
    }
    String::from_utf8(bytes.to_vec()).ok()
}

/// A JSON object of `key -> text`, as a language file is: the string entries are kept where they
/// are not blank, and anything else in the object is skipped rather than refused — a number, a
/// nested object or a `null` in a hand-edited file is one key with nothing to say, not a file the
/// app should stop reading. A file that is not JSON at all, or not an object, is the error the
/// tray's row reports.
fn parse_lenient(text: &str) -> Result<BTreeMap<String, String>, String> {
    let value: serde_json::Value = serde_json::from_str(text).map_err(|error| error.to_string())?;
    let object = value
        .as_object()
        .ok_or_else(|| "the file does not hold a JSON object".to_string())?;

    let mut map = BTreeMap::new();
    for (key, value) in object {
        if let Some(string) = value.as_str() {
            if !string.trim().is_empty() {
                map.insert(key.clone(), string.to_string());
            }
        }
    }
    Ok(map)
}

/// The baked English table of a set of locales, which every effective table stands on and which is
/// what "missing keys" is counted against.
fn english_of(locales: &[Locale]) -> Option<BTreeMap<String, String>> {
    locales
        .iter()
        .find(|locale| locale.code.eq_ignore_ascii_case(ENGLISH))
        .and_then(|locale| locale.baked_map().cloned())
}

/// The table a locale is answered from: baked English, baked locale, user file — laid one over the
/// next so each later layer wins only the keys it carries.
fn table_for(requested_code: &str, locales: &[Locale]) -> BTreeMap<String, String> {
    let mut table = english_of(locales).unwrap_or_default();
    let Some(locale) = locales
        .iter()
        .find(|locale| locale.code.eq_ignore_ascii_case(requested_code))
    else {
        return table;
    };
    if !locale.code.eq_ignore_ascii_case(ENGLISH) {
        if let Some(baked) = locale.baked_map() {
            table.extend(baked.clone());
        }
    }
    if let Some(user) = &locale.user {
        table.extend(user.strings.clone());
    }
    table
}

/// The name a language is listed under: its own file's `_name`, the user's copy first, then the
/// baked one, and the code alone where neither says one.
fn display_name(locale: &Locale) -> String {
    locale
        .user
        .as_ref()
        .and_then(|user| user.strings.get(NAME_KEY).map(String::as_str))
        .or(locale.baked_name.as_deref())
        .map(str::trim)
        .filter(|name| !name.is_empty())
        .map(str::to_string)
        .unwrap_or_else(|| locale.code.clone())
}

/// How many keys of the baked English file the locale's user file does not carry — zero where
/// there is no user file, and zero where the file could not be read at all (the row reports that
/// instead: a count of what a file lacks would be every key of it, which says less).
fn missing_count(locale: &Locale, english: Option<&BTreeMap<String, String>>) -> usize {
    let (Some(user), Some(english)) = (&locale.user, english) else {
        return 0;
    };
    if user.error.is_some() {
        return 0;
    }
    english
        .keys()
        .filter(|key| !key.starts_with('_'))
        .filter(|key| {
            user.strings
                .get(*key)
                .is_none_or(|text| text.trim().is_empty())
        })
        .count()
}

/// The locale a `language` setting names: `system` (or nothing) asks the machine's own language,
/// and a code asks for itself; a code no loaded file answers to resolves to English, while the
/// setting keeps what it says so the tray can mark what is really in force.
fn resolve(setting: &str, locales: &[Locale], system_locale: &str) -> String {
    let wanted = setting.trim();
    if wanted.is_empty() || wanted.eq_ignore_ascii_case(SYSTEM) {
        return resolve_system(locales, system_locale);
    }
    locales
        .iter()
        .find(|locale| locale.code.eq_ignore_ascii_case(wanted))
        .map(|locale| locale.code.clone())
        .unwrap_or_else(|| ENGLISH.to_string())
}

/// `system`: the machine's own UI language where a loaded file is that language, else a file of
/// the same primary language (`de-AT` on a machine read as `de-DE`), else English.
fn resolve_system(locales: &[Locale], system_locale: &str) -> String {
    if let Some(exact) = locales
        .iter()
        .find(|locale| locale.code.eq_ignore_ascii_case(system_locale))
    {
        return exact.code.clone();
    }
    let primary = |code: &str| code.split('-').next().unwrap_or(code).to_ascii_lowercase();
    let wanted = primary(system_locale);
    if !wanted.is_empty() {
        // Chinese is one primary subtag over two scripts: a Windows UI in Traditional Chinese
        // (`zh-HK`, `zh-MO`, `zh-Hant`) is answered by the Traditional file where the build
        // carries one, rather than by whichever Chinese file happens to sort first.
        if wanted == "zh" {
            let traditional = system_locale.split('-').skip(1).any(|part| {
                part.eq_ignore_ascii_case("hant")
                    || part.eq_ignore_ascii_case("tw")
                    || part.eq_ignore_ascii_case("hk")
                    || part.eq_ignore_ascii_case("mo")
            });
            let traditional_code = |code: &str| {
                let lower = code.to_ascii_lowercase();
                lower.contains("hant")
                    || lower.ends_with("-tw")
                    || lower.ends_with("-hk")
                    || lower.ends_with("-mo")
            };
            if let Some(found) = locales
                .iter()
                .filter(|locale| primary(&locale.code) == wanted)
                .find(|locale| traditional_code(&locale.code) == traditional)
            {
                return found.code.clone();
            }
        }
        if let Some(found) = locales
            .iter()
            .find(|locale| primary(&locale.code) == wanted)
        {
            return found.code.clone();
        }
    }
    ENGLISH.to_string()
}

/// What language Windows' own UI speaks, as a locale name (`ja-JP`): the user's UI language,
/// turned into the tag the Shell writes — the same spelling `language` in `config.ini` and a
/// language file's name use. Empty where Windows answers nothing, which resolves like a machine
/// whose language this app has no file for: English.
#[cfg(windows)]
fn os_ui_locale() -> String {
    use windows::Win32::Globalization::{GetUserDefaultUILanguage, LCIDToLocaleName};

    // `LOCALE_NAME_MAX_LENGTH` is 85 in the SDK's headers, and no binding of the `windows` crate
    // carries the constant: it is a `#define`, not a symbol. `MAKELCID(langid, SORT_DEFAULT)` is
    // the langid itself, since `SORT_DEFAULT` is zero.
    const LOCALE_NAME_MAX_LENGTH: usize = 85;

    let langid = unsafe { GetUserDefaultUILanguage() };
    let mut buffer = [0u16; LOCALE_NAME_MAX_LENGTH];
    let written = unsafe { LCIDToLocaleName(langid as u32, Some(&mut buffer), 0) };
    if written <= 0 {
        return String::new();
    }
    let len = (written as usize).saturating_sub(1).min(buffer.len());
    String::from_utf16_lossy(&buffer[..len])
}

#[cfg(not(windows))]
fn os_ui_locale() -> String {
    String::new()
}

/// Write a file beside itself and move it into place, the way the app's configuration writes: a
/// write that is cut short leaves the file that was there rather than a half of the new one.
fn write_atomically(path: &std::path::Path, bytes: &[u8]) -> Result<(), String> {
    let temporary = path.with_extension(format!("{EXTENSION}.tmp"));
    fs::write(&temporary, bytes).map_err(|error| format!("{}: {error}", temporary.display()))?;
    fs::rename(&temporary, path).map_err(|error| format!("{}: {error}", path.display()))
}

#[cfg(not(test))]
fn read() -> std::sync::RwLockReadGuard<'static, Store> {
    STORE
        .read()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
}

fn with_store<R>(f: impl FnOnce(&Store) -> R) -> R {
    #[cfg(not(test))]
    {
        let store = read();
        f(&store)
    }

    #[cfg(test)]
    {
        STORE.with(|store| f(&store.borrow()))
    }
}

fn with_store_mut<R>(f: impl FnOnce(&mut Store) -> R) -> R {
    #[cfg(not(test))]
    {
        let mut store = STORE
            .write()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        f(&mut store)
    }

    #[cfg(test)]
    {
        STORE.with(|store| f(&mut store.borrow_mut()))
    }
}

#[cfg(test)]
mod tests;
