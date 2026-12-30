//! Text-theme loading and scope lookups for text previews.
//!
//! Two bundled TextMate themes (Atom One Light, One Dark Pro) are embedded with `include_str!`
//! from `assets/themes/*.tmTheme` (converted from the VS Code themes; see `assets/themes/NOTICE.md`),
//! so no file on disk or install step is needed. Each parses once on first use through `Lazy`, and
//! the result (including `None`) lives for the process lifetime.
//!
//! Custom `.tmTheme` files in the user's `theme` folder are read on demand: listing the folder
//! (`src/config/theme_files.rs::names`) only reads stems; file bytes are read by `custom`/`load_file`
//! when a theme is asked for. A missing, unreadable, over-budget or unparseable file falls back to
//! `LIGHT` in `loaded`. `refresh_custom` (called on every tray-menu build in
//! `src/shell/tray/menus.rs`) clears the name cache and bumps `CUSTOM_GENERATION`; unchanged files
//! are reused from `LOADED_FILES` by `(len, modified)`.
//! XREF: `src/text/text_preview/document.rs::DocKey` (`theme_generation`).

use crate::config::config::{read_within_budget, TextTheme};
use crate::config::theme_files;
use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::io::Cursor;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Mutex;
use std::time::SystemTime;
use syntect::highlighting::{Color, Highlighter, Style, Theme, ThemeSet};
use syntect::parsing::Scope;

const ATOM_ONE_LIGHT: &str = include_str!("../../assets/themes/atom-one-light.tmTheme");
const ONE_DARK_PRO: &str = include_str!("../../assets/themes/one-dark-pro.tmTheme");

/// Parsed theme + scope resolver.
/// INVARIANT: `theme` is leaked once to `&'static Theme` because syntect's `Highlighter<'a>`
/// borrows it; the value is never rebuilt or dropped.
pub struct LoadedTheme {
    theme: &'static Theme,
    highlighter: Highlighter<'static>,
}

impl LoadedTheme {
    pub fn theme(&self) -> &'static Theme {
        self.theme
    }

    /// Background color of the preview page.
    /// CONTRACT: `settings.background`, or opaque white (`255,255,255,255`) when unset (a custom
    /// theme may set only one of background/foreground; see `parse`).
    pub fn background(&self) -> Color {
        self.theme.settings.background.unwrap_or(Color {
            r: 255,
            g: 255,
            b: 255,
            a: 255,
        })
    }

    /// Color of text that no scope rule claims.
    /// CONTRACT: `settings.foreground`, or opaque black (`0,0,0,255`) when unset.
    pub fn foreground(&self) -> Color {
        self.theme.settings.foreground.unwrap_or(Color {
            r: 0,
            g: 0,
            b: 0,
            a: 255,
        })
    }

    /// Style for a TextMate scope stack, e.g. `["markup.heading", "markup.heading.1.markdown"]`.
    /// CONTRACT: scopes `Scope::new` rejects are dropped from the stack (an all-invalid stack
    /// yields the default style); unmatched scopes fall back to the theme's foreground via
    /// `Highlighter::style_for_stack` (`get_default` = settings foreground/background).
    pub fn style_for_scopes(&self, scopes: &[&str]) -> Style {
        let stack: Vec<Scope> = scopes
            .iter()
            .filter_map(|scope| Scope::new(scope).ok())
            .collect();
        self.highlighter.style_for_stack(&stack)
    }
}

fn parse(source: &[u8]) -> Option<LoadedTheme> {
    let theme = ThemeSet::load_from_reader(&mut Cursor::new(source)).ok()?;

    // CONTRACT: reject a plist that sets neither `settings.background` nor `settings.foreground`
    // (a non-theme plist with the `.tmTheme` extension) -> `None`, which `custom` caches and
    // `loaded` turns into the default theme.
    if theme.settings.background.is_none() && theme.settings.foreground.is_none() {
        return None;
    }

    // INVARIANT: leak once; `Highlighter` borrows `&'static Theme` for the process lifetime.
    let theme: &'static Theme = Box::leak(Box::new(theme));

    Some(LoadedTheme {
        theme,
        highlighter: Highlighter::new(theme),
    })
}

/// Bundled Atom One Light; also the fallback for every missing/broken custom theme (`loaded`).
static LIGHT: Lazy<Option<LoadedTheme>> = Lazy::new(|| parse(ATOM_ONE_LIGHT.as_bytes()));
/// Bundled One Dark Pro.
static DARK: Lazy<Option<LoadedTheme>> = Lazy::new(|| parse(ONE_DARK_PRO.as_bytes()));

/// Custom themes by the caller's requested name -> parsed theme, or `None` for
/// missing/unreadable/unparseable.
/// INVARIANT: `None` is cached too, so a bad file is not re-read on every repaint; cleared only by
/// `refresh_custom`. Key is the requested name string (not canonicalised).
static CUSTOM: Lazy<Mutex<HashMap<String, Option<&'static LoadedTheme>>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// Number of `refresh_custom` readings (starts 0, bumps once per tray-menu build).
/// `src/text/text_preview/document.rs::{DocKey, document, document_held}` stores it in
/// `theme_generation` for `TextTheme::Custom`, so a document styled against an earlier reading
/// (file edited/repaired under a running app) misses the cache.
static CUSTOM_GENERATION: AtomicU64 = AtomicU64::new(0);

/// Cached parse of a custom theme file + the file version it was parsed from.
/// INVARIANT: identity is `(len, modified)`; `refresh_custom` clears `CUSTOM` names, not
/// `LOADED_FILES`, so an unchanged file keeps its leaked `&'static LoadedTheme` and is not
/// re-parsed/leaked again on every refresh (`LoadedTheme` cannot be rebuilt in place because
/// `Highlighter` borrows it).
/// GOTCHA: `modified` is `Option<SystemTime>`; if `metadata.modified()` fails (`None`) on both
/// loads, a same-length edit still matches and reuses the old parse.
struct LoadedFile {
    len: u64,
    modified: Option<SystemTime>,
    theme: &'static LoadedTheme,
}

/// Parsed custom themes by path; survives `refresh_custom` and is re-validated by metadata on
/// every `load_file` call.
static LOADED_FILES: Lazy<Mutex<HashMap<PathBuf, LoadedFile>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// Theme for `kind`: `Light`/`Dark` -> bundled `LIGHT`/`DARK`; `Custom(name)` -> `custom(name)`,
/// falling back to `LIGHT` (Atom One Light) when the file is absent/unreadable/unparseable.
/// CONTRACT: a broken custom file never drops the preview; `None` (only if the embedded `LIGHT`
/// itself failed to parse) drops the preview rather than guessing colors.
pub fn loaded(kind: TextTheme) -> Option<&'static LoadedTheme> {
    match kind {
        TextTheme::Light => LIGHT.as_ref(),
        TextTheme::Dark => DARK.as_ref(),
        TextTheme::Custom(name) => custom(name).or_else(|| LIGHT.as_ref()),
    }
}

/// Custom theme for `name`, cached in `CUSTOM` (including `None`).
/// CONTRACT: `None` when `theme_files::path_of` finds no `.tmTheme` with that stem (case-insensitive
/// match; the folder's spelling wins), when `load_file` cannot stat/read/parse the file, or when
/// the file exceeds `src/config/config/defaults.rs::read_within_budget` (the file is read whole
/// for the parse).
pub fn custom(name: &str) -> Option<&'static LoadedTheme> {
    let mut themes = match CUSTOM.lock() {
        Ok(themes) => themes,
        Err(poisoned) => poisoned.into_inner(),
    };
    if let Some(loaded) = themes.get(name) {
        return *loaded;
    }

    let loaded = theme_files::path_of(name).and_then(|path| load_file(&path));

    themes.insert(name.to_string(), loaded);
    loaded
}

/// Theme at `path`, reusing the leaked `&'static LoadedTheme` while `(len, modified)` matches the
/// `LOADED_FILES` entry; otherwise `read_within_budget` -> `parse` -> leak and record.
/// WHY: each fresh parse leaks a `Theme` + `LoadedTheme` (hundreds of KB), so a refresh that only
/// cleared menu names must cost one `metadata` call per unchanged file, not a re-parse.
fn load_file(path: &Path) -> Option<&'static LoadedTheme> {
    let metadata = std::fs::metadata(path).ok()?;
    let len = metadata.len();
    let modified = metadata.modified().ok();

    if let Ok(files) = LOADED_FILES.lock() {
        if let Some(held) = files.get(path) {
            if held.len == len && held.modified == modified {
                return Some(held.theme);
            }
        }
    }

    let loaded = read_within_budget(path).and_then(|source| parse(&source))?;
    let theme: &'static LoadedTheme = Box::leak(Box::new(loaded));

    if let Ok(mut files) = LOADED_FILES.lock() {
        files.insert(
            path.to_path_buf(),
            LoadedFile {
                len,
                modified,
                theme,
            },
        );
    }

    Some(theme)
}

/// Clear `CUSTOM` names and bump `CUSTOM_GENERATION`; called on every tray-menu build
/// (`src/shell/tray/menus.rs`), so the menu lists the folder as it is now and cached documents
/// styled against the previous reading miss (`text_preview::document::DocKey`).
/// `LOADED_FILES` is kept: `load_file` re-stats each file and reuses unchanged parses, re-reading
/// added/removed/edited ones on the next `custom` call.
/// GOTCHA: a poisoned `CUSTOM` lock skips the clear (generation still bumps).
pub fn refresh_custom() {
    if let Ok(mut themes) = CUSTOM.lock() {
        themes.clear();
    }
    CUSTOM_GENERATION.fetch_add(1, Ordering::Relaxed);
}

/// Current `CUSTOM_GENERATION` reading; keyed into `DocKey::theme_generation` by
/// `src/text/text_preview/document.rs`.
pub fn generation() -> u64 {
    CUSTOM_GENERATION.load(Ordering::Relaxed)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn bundled_themes_parse_and_resolve_scopes() {
        let light = loaded(TextTheme::Light).expect("bundled light theme");
        let dark = loaded(TextTheme::Dark).expect("bundled dark theme");
        assert_ne!(light.background(), dark.background());

        // Invalid atom names are dropped by `Scope::new`; the stack still resolves to a style.
        let _ = light.style_for_scopes(&["source.rust", "keyword.control.rust"]);
        let _ = dark.style_for_scopes(&["not a valid scope!!!"]);

        // Info-panel inks on light themes (`src/text/pin_chrome/primitives.rs::ChromePalette::current`):
        // caption = `support.function` (`#0184BC`), value = `variable` (`#E45649`).
        assert_eq!(
            crate::text::text_paint::rgb(light.style_for_scopes(&["support.function"]).foreground),
            [1, 132, 188],
            "Atom One Light's support-function color is the cyan-blue the panel captions use"
        );
        assert_eq!(
            crate::text::text_paint::rgb(light.style_for_scopes(&["variable"]).foreground),
            [228, 86, 73],
            "Atom One Light's variable color is the red-orange the panel values use"
        );
        assert_eq!(
            crate::text::text_paint::rgb(
                dark.style_for_scopes(&["variable.interpolation"])
                    .foreground
            ),
            [224, 108, 117],
            "One Dark Pro's interpolation color is its red"
        );
    }

    #[test]
    fn missing_custom_theme_falls_back_to_light_and_refresh_bumps_generation() {
        let before = generation();
        refresh_custom();
        assert!(generation() > before);

        let fallback = loaded(TextTheme::Custom("nonexistent-theme-for-unit-test"))
            .expect("falls back to bundled light");
        let light = loaded(TextTheme::Light).expect("bundled light");
        assert_eq!(fallback.background(), light.background());
    }

    #[test]
    fn parse_rejects_garbage_bytes() {
        assert!(parse(b"not a plist").is_none());
    }

    #[test]
    fn an_unchanged_theme_file_is_reused_rather_than_parsed_and_leaked_again() {
        let folder = std::env::temp_dir().join(format!(
            "rust-hover-preview-theme-cache-{}",
            std::process::id()
        ));
        std::fs::create_dir_all(&folder).expect("temp folder");
        let path = folder.join("reused.tmTheme");
        std::fs::write(&path, ATOM_ONE_LIGHT).expect("write theme");

        let first = load_file(&path).expect("the theme parses");
        let again = load_file(&path).expect("the theme parses");
        assert!(
            std::ptr::eq(first, again),
            "an unchanged theme file is the one already parsed"
        );

        std::fs::write(&path, format!("{ATOM_ONE_LIGHT}\n")).expect("rewrite theme");
        let updated = load_file(&path).expect("the edited theme parses");
        assert!(
            !std::ptr::eq(first, updated),
            "a theme file whose bytes changed is parsed afresh"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }
}
