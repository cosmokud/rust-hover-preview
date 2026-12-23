//! The color themes a text preview can be painted with, and the scope lookups the
//! renderer uses to ask one for a color.
//!
//! The two bundled themes are TextMate themes generated from the VS Code themes of
//! the same name (see `assets/themes/NOTICE.md`) and embedded in the binary, so
//! the preview depends on no file on disk and no installation step. Each is parsed
//! once, on first use, and the parse result — including a failure — is kept for
//! the lifetime of the process.
//!
//! A `.tmTheme` file in the user's `theme` folder is read from disk on the same
//! terms and one step later: the file is read when a theme is asked for, not when
//! the folder is listed, so a folder of files costs nothing until one of them is
//! chosen. A file that is missing, unreadable, or not a theme at all is painted
//! with the default instead (see [`loaded`]), and the files are dropped and read
//! again whenever the tray menu is built, which is how a theme that was edited or
//! repaired since it was chosen is the one the next preview shows.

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

/// A parsed theme plus the scope resolver built from it.
///
/// `Highlighter` borrows the theme it was built from, so the theme is leaked
/// once: it lives as long as the process and is never rebuilt.
pub struct LoadedTheme {
    theme: &'static Theme,
    highlighter: Highlighter<'static>,
}

impl LoadedTheme {
    pub fn theme(&self) -> &'static Theme {
        self.theme
    }

    /// Background color of the preview page.
    pub fn background(&self) -> Color {
        self.theme.settings.background.unwrap_or(Color {
            r: 255,
            g: 255,
            b: 255,
            a: 255,
        })
    }

    /// Color of text that no scope rule claims.
    pub fn foreground(&self) -> Color {
        self.theme.settings.foreground.unwrap_or(Color {
            r: 0,
            g: 0,
            b: 0,
            a: 255,
        })
    }

    /// Style for a TextMate scope stack, such as `markup.heading` followed by
    /// `markup.heading.1.markdown`. A scope the theme says nothing about falls
    /// back to the theme's own foreground, which is what the renderer wants, and
    /// a scope the parser rejects is simply left out of the stack.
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

    // A theme says what its page and its text are; a file that parses and names
    // neither is a plist of some other kind wearing the extension, and guessing
    // colors for it would be worse than the default.
    if theme.settings.background.is_none() && theme.settings.foreground.is_none() {
        return None;
    }

    let theme: &'static Theme = Box::leak(Box::new(theme));

    Some(LoadedTheme {
        theme,
        highlighter: Highlighter::new(theme),
    })
}

static LIGHT: Lazy<Option<LoadedTheme>> = Lazy::new(|| parse(ATOM_ONE_LIGHT.as_bytes()));
static DARK: Lazy<Option<LoadedTheme>> = Lazy::new(|| parse(ONE_DARK_PRO.as_bytes()));

/// The user's themes by the name they were asked for, parsed once each — the ones
/// that did not parse included, which are an answer too: a folder of files that
/// are not themes would otherwise be read again on every repaint.
static CUSTOM: Lazy<Mutex<HashMap<String, Option<&'static LoadedTheme>>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// How many times the user's themes have been read, so that a parsed document can
/// say which reading it was styled against. A theme file edited under a running
/// app is a different theme, and the lines colored with the old one cannot be
/// handed out for it.
static CUSTOM_GENERATION: AtomicU64 = AtomicU64::new(0);

/// A user's theme that has been parsed, and the version of its file the parse was of.
///
/// `LoadedTheme` is leaked to a `&'static` value because a `Highlighter` borrows the
/// theme it was built from, so the value cannot be rebuilt and replaced in place. A refresh
/// clears the names the menu lists, not this map: a theme whose file is unchanged is the same
/// theme, and reusing the value keeps every refresh from leaking a fresh copy of it.
struct LoadedFile {
    len: u64,
    modified: Option<SystemTime>,
    theme: &'static LoadedTheme,
}

static LOADED_FILES: Lazy<Mutex<HashMap<PathBuf, LoadedFile>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// The theme for `kind`: its own file for a theme that came from the `theme`
/// folder, the bundled file for the two that ship, and, when a file cannot be
/// read or is not a theme, the default — a broken file is not allowed to take the
/// preview with it.
///
/// `None`, which the bundled files make impossible in practice, drops the preview
/// rather than painting it with guessed colors.
pub fn loaded(kind: TextTheme) -> Option<&'static LoadedTheme> {
    match kind {
        TextTheme::Light => LIGHT.as_ref(),
        TextTheme::Dark => DARK.as_ref(),
        TextTheme::Custom(name) => custom(name).or_else(|| LIGHT.as_ref()),
    }
}

/// The theme a file in the `theme` folder holds, or `None` when the folder has no
/// theme by that name, when the file cannot be read, or when what it holds is not
/// a theme. A file is read whole for the parse, so it is read under the budget every
/// other file is read under; one past it is answered with the default rather than
/// with memory it has no business asking for.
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

/// Read and parse the theme at `path`, or answer the `&'static` one already parsed for the same
/// version of the file.
///
/// The file's length and modification time are what say it is the same file: a theme edited in
/// place is parsed afresh, while a refresh that only cleared the menu's names costs a metadata
/// call for every theme that has not changed rather than a parse and a leak of hundreds of KB.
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

/// Forgets which name is which theme and counts a new reading, so that the folder as it
/// is now is what the next menu lists and the next preview paints. Built with the
/// tray menu, which is the one moment a user is looking at the files that back
/// these names.
///
/// A file that has not changed since it was last read is answered from `LOADED_FILES`
/// rather than parsed and leaked again; a file added, removed or edited is noticed by its
/// own name and version the next time a preview asks for it.
pub fn refresh_custom() {
    if let Ok(mut themes) = CUSTOM.lock() {
        themes.clear();
    }
    CUSTOM_GENERATION.fetch_add(1, Ordering::Relaxed);
}

/// Which reading of the user's themes is current; see `CUSTOM_GENERATION`.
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

        // Valid and invalid scopes both resolve without panicking.
        let _ = light.style_for_scopes(&["source.rust", "keyword.control.rust"]);
        let _ = dark.style_for_scopes(&["not a valid scope!!!"]);

        // The info panel takes its caption and value inks from the theme on a light theme:
        // Atom One Light's dark red `#CA1243` interpolation color for captions and its
        // red-orange `#E45649` variable color for values.
        assert_eq!(
            crate::text::text_paint::rgb(
                light
                    .style_for_scopes(&["variable.interpolation"])
                    .foreground
            ),
            [202, 18, 67],
            "Atom One Light's interpolation color is its dark red"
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
