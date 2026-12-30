//! `theme` folder beside `config.ini`: user-dropped `.tmTheme` files and the names the tray
//! menu and `config.ini` know them by (`TextTheme::Custom`, written as `custom:<name>`).
//!
//! A theme is a regular file whose extension is `.tmTheme` (ASCII case-insensitive; Windows
//! filenames are case-insensitive) with a non-empty stem; the stem is the theme name.
//! Nothing here parses a theme: `src/text/text_theme.rs::loaded` decides validity, and an
//! unparseable file still lists and paints with `Light` while its name stays in `config.ini`.

use std::fs;
use std::path::{Path, PathBuf};

/// Theme file extension, leading dot included. `path_of` joins it back to the stem;
/// `theme_name` compares it to `Path::extension()`'s dotless form, ASCII-case-insensitively.
pub const EXTENSION: &str = ".tmTheme";

/// User theme folder (`<config folder>/theme`), or `None` when no config folder is known.
/// XREF: `src/config/config/settings_io.rs::AppConfig::theme_dir`
pub fn dir() -> Option<PathBuf> {
    crate::config::config::AppConfig::theme_dir()
}

/// Create the theme folder if missing (`AppConfig::load` calls this) so users have a known
/// path to drop files into. Errors are ignored.
pub fn ensure() {
    if let Some(dir) = dir() {
        let _ = fs::create_dir_all(dir);
    }
}

/// Theme names (file stems) in the folder, sorted case-insensitively for the tray menu
/// (which truncates to `MAX_TRAY_CUSTOM_THEMES`).
/// CONTRACT: absent/unreadable folder -> empty `Vec`; only regular files whose extension is
/// `.tmTheme` and whose stem is non-empty count. Bundled themes are unaffected either way.
pub fn names() -> Vec<String> {
    let Some(dir) = dir() else {
        return Vec::new();
    };
    let Ok(entries) = fs::read_dir(dir) else {
        return Vec::new();
    };

    let mut names: Vec<String> = entries
        .flatten()
        .filter(|entry| {
            entry
                .file_type()
                .map(|kind| kind.is_file())
                .unwrap_or(false)
        })
        .filter_map(|entry| Some(theme_name(&entry.path())?.to_string()))
        .collect();

    // WHY: lowercase fold first so `atom` sorts before `Solarized`; original spelling breaks
    // ties deterministically.
    names.sort_by(|a, b| {
        a.to_lowercase()
            .cmp(&b.to_lowercase())
            .then_with(|| a.cmp(b))
    });
    names
}

/// On-disk spelling of the theme matching a hand-written name, or `None` if the folder has no
/// such file. `stem` trims and strips an optional `.tmTheme` (ASCII case-insensitive), then
/// compares Unicode-lowercased against each held name: `Solarized`, `solarized` and
/// `solarized.tmTheme` all match file `Solarized.tmTheme`.
pub fn find(name: &str) -> Option<String> {
    let wanted = stem(name).to_lowercase();
    names()
        .into_iter()
        .find(|held| held.to_lowercase() == wanted)
}

/// Full path of the theme file for `name`, resolved through [`find`].
/// CONTRACT: the filename appended is the folder's own spelling, never the caller's string,
/// so `..` or other non-matching names can never be joined into a path.
pub fn path_of(name: &str) -> Option<PathBuf> {
    let name = find(name)?;
    dir().map(|dir| dir.join(format!("{name}{EXTENSION}")))
}

/// Theme name for a path: `None` unless it has extension `.tmTheme` (ASCII case-insensitive)
/// and a non-empty stem. Regular-file filtering happens in `names()`.
fn theme_name(path: &Path) -> Option<&str> {
    let extension = path.extension()?.to_str()?;
    if !extension.eq_ignore_ascii_case(EXTENSION.trim_start_matches('.')) {
        return None;
    }

    // `Path::extension()` is `None` for leading-dot names (`.tmTheme`, `.gitignore`), so they
    // never reach the stem check; `(!name.is_empty())` rejects an empty stem.
    let name = path.file_stem()?.to_str()?;
    (!name.is_empty()).then_some(name)
}

/// Normalize a written theme name to a stem: trim; strip a trailing `.tmTheme` (ASCII
/// case-insensitive) and trim again. Length underflow is rejected via `checked_sub`, and a
/// non-char-boundary tail via `get`.
fn stem(name: &str) -> &str {
    let name = name.trim();
    let Some(start) = name.len().checked_sub(EXTENSION.len()) else {
        return name;
    };

    match name.get(start..) {
        Some(tail) if tail.eq_ignore_ascii_case(EXTENSION) => name[..start].trim(),
        _ => name,
    }
}
