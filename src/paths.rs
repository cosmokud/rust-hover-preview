//! Path spellings the Shell and external tools accept, the per-run data root, and the hook DLL
//! search.
//!
//! The Explorer hook canonicalizes to the verbatim `\\?\` form, which Shell calls, browser URLs and
//! media sources cannot open; `plain_path` strips the prefix (`\\?\UNC\server\share` ->
//! `\\server\share`, a share keeps its server). `forward_slashes`, `file_url`,
//! `file_url_literal` and `short_path` build on that plain form.
//!
//! Also owns the custom preview hook DLL search (`hook_dll`). Its presence gates the preset
//! `Placement` row's `Hook` choice, the `Capture Technique` row's `InProcessHook` choice and the
//! fresh-preset default (`src/config/config/custom_presets.rs::CustomPlacement::default_on_this_machine`,
//! `src/ui/custom_preview_settings.rs::placement_selectable`). The preview loads the DLL from the
//! same search (`src/ui/preview_window/custom_preview.rs::find_hook_dll`), so "the DLL is there"
//! cannot mean two things in two modules.

use std::path::{Path, PathBuf};
use std::sync::OnceLock;

/// Per-run data root, `Some` only in a portable run: the folder holding `config.ini`, `theme`,
/// `lang`, `engines`, `webview`, `libreoffice`, `cli-office`, `.env.local` and the hook DLL user
/// folder (`src/config/config/settings_io.rs::AppConfig::folder`,
/// `src/app/engine_processes.rs::state_folder`,
/// `src/engines/webview_preview/environment.rs::profile_root`,
/// `src/engines/libreoffice_render.rs::workspace`, `src/engines/cli_office_render.rs::workspace`,
/// `src/app/local_env.rs::local_env_path`, `hook_user_folder`).
///
/// Portable: a `.portable` file beside the executable puts the root at
/// `<exe_dir>/rust-hover-preview`, so an unzip keeps its files beside itself; non-portable runs get
/// `None` and consumers use `%APPDATA%\rust-hover-preview` for config/theme/lang and
/// `%LOCALAPPDATA%\rust-hover-preview` for engine/browser/workspace state.
///
/// WHY: one root for every portable file — a split across `%APPDATA%` and `%LOCALAPPDATA%` would
/// make "nothing left on the machine" depend on every consumer agreeing.
///
/// INVARIANT: `cfg(test)` builds always return `None` (`portable_root()` is `None` under
/// `#[cfg(test)]`), so no test sees a portable root regardless of markers beside the test binary;
/// callers needing isolation pick a `#[cfg(test)]` test folder before asking (`AppConfig::folder`,
/// `engine_processes::state_folder`, `webview_preview::environment::profile_root`).
pub(crate) fn data_root() -> Option<&'static Path> {
    static ROOT: OnceLock<Option<PathBuf>> = OnceLock::new();
    ROOT.get_or_init(portable_root).as_deref()
}

// cfg(test): never portable (see `data_root` INVARIANT).
#[cfg(test)]
fn portable_root() -> Option<PathBuf> {
    None
}

#[cfg(not(test))]
fn portable_root() -> Option<PathBuf> {
    let dir = std::env::current_exe().ok()?.parent()?.to_path_buf();
    // `.portable` beside the exe marks a portable run; only its existence is checked, contents are
    // ignored.
    dir.join(".portable")
        .is_file()
        .then(|| dir.join("rust-hover-preview"))
}

/// Whether this run has a portable data root (`data_root().is_some()`); always `false` under
/// `cfg(test)`.
pub(crate) fn portable() -> bool {
    data_root().is_some()
}

/// Shell-acceptable spelling of `path`: strips the verbatim prefix.
/// CONTRACT: `\\?\UNC\server\share` -> `\\server\share`; other `\\?\...` loses `\\?\`;
/// non-verbatim paths are returned unchanged (lossy UTF-16 conversion via `to_string_lossy`).
pub(crate) fn plain_path(path: &Path) -> String {
    let text = path.to_string_lossy();

    match text.strip_prefix(r"\\?\UNC\") {
        Some(rest) => format!(r"\\{rest}"),
        None => text.strip_prefix(r"\\?\").unwrap_or(&text).to_string(),
    }
}

/// Plain path with `\` replaced by `/` (e.g. `E:/Videos/a b.mkv`); no URL escaping.
///
/// CONTRACT: UNC paths become `//server/share/...`; for cross-platform tools that read `/` but
/// treat `\` as an escape (`ffmpeg`'s option parser and similar CLIs) — this is a path, not a URL.
pub(crate) fn forward_slashes(path: &Path) -> String {
    plain_path(path).replace('\\', "/")
}

/// 8.3 short spelling of `path` (e.g. `E:\VIDEO~1\A~1.MKV`) where the volume has one.
///
/// `None` when the path does not exist, the volume has 8.3 name creation disabled, the API fails,
/// or the 8.3 spelling equals the plain spelling — the caller falls back to `plain_path` (e.g.
/// `src/config/config/custom_presets.rs::CustomPathMethod::ShortPath`).
pub(crate) fn short_path(path: &Path) -> Option<String> {
    use windows::core::PCWSTR;
    use windows::Win32::Storage::FileSystem::GetShortPathNameW;

    let plain = plain_path(path);
    let wide: Vec<u16> = plain.encode_utf16().chain(std::iter::once(0)).collect();
    let mut asked = 0u32;
    let mut buffer = vec![0u16; 260];
    loop {
        let answered = unsafe { GetShortPathNameW(PCWSTR(wide.as_ptr()), Some(&mut buffer)) };
        // CONTRACT: `GetShortPathNameW` returns the copied length excluding the NUL on success, or
        // the required buffer length including the NUL when `buffer` is too small. Retry with
        // `held + 1` elements; at most 3 API calls total.
        if answered == 0 {
            return None;
        }
        let held = answered as usize;
        if held < buffer.len() {
            let short = String::from_utf16_lossy(&buffer[..held]);
            return (short != plain).then_some(short);
        }
        if asked >= 2 {
            return None;
        }
        asked += 1;
        buffer = vec![0u16; held + 1];
    }
}

/// `file://` URL for an absolute path: `file:///E:/Videos/a%20b.mkv`, or
/// `file://server/share/a.mkv` for a UNC share. `None` for a non-absolute path.
///
/// CONTRACT: `\` becomes `/`; only `' '` -> `%20`, `'#'` -> `%23`, `'?'` -> `%3F` and `'%'` ->
/// `%25` are escaped; other characters pass through unchanged.
pub(crate) fn file_url(path: &Path) -> Option<String> {
    file_url_of(path, true)
}

/// Same URL as `file_url` with no escaping (`file:///E:/Videos/a b.mkv`); separators still become
/// `/`. For programs that pass `%20` through to the filesystem literally.
pub(crate) fn file_url_literal(path: &Path) -> Option<String> {
    file_url_of(path, false)
}

fn file_url_of(path: &Path, escape: bool) -> Option<String> {
    if !path.is_absolute() {
        return None;
    }

    let local = plain_path(path);

    let (mut url, rest) = match local.strip_prefix(r"\\") {
        Some(share) => (String::from("file://"), share.to_string()),
        None => (String::from("file:///"), local),
    };

    for character in rest.chars() {
        match character {
            '\\' => url.push('/'),
            ' ' if escape => url.push_str("%20"),
            '#' if escape => url.push_str("%23"),
            '?' if escape => url.push_str("%3F"),
            '%' if escape => url.push_str("%25"),
            other => url.push(other),
        }
    }

    Some(url)
}

/// File name `hook_dll_candidates` appends; no directory component.
pub(crate) const HOOK_DLL_NAME: &str = "custom_preview_hook.dll";

/// First existing candidate from `hook_dll_candidates(exe_dir, hook_user_folder())`: beside the
/// executable (portable zip carries its own copy), one level above (test binaries run from
/// `target/<profile>/deps/` while the built DLL sits in `target/<profile>/`), then the per-user
/// folder (`hook_user_folder`). `None` if no candidate passes `is_file()`.
pub(crate) fn hook_dll() -> Option<PathBuf> {
    let dir = std::env::current_exe().ok()?.parent()?.to_path_buf();
    hook_dll_candidates(&dir, hook_user_folder())
        .into_iter()
        .find(|path| path.is_file())
}

/// Candidate DLL paths in `hook_dll` search order: `<dir>`, parent of `<dir>` if any, then
/// `user_folder` if any. Does not check existence.
pub(crate) fn hook_dll_candidates(dir: &Path, user_folder: Option<PathBuf>) -> Vec<PathBuf> {
    let mut candidates = vec![dir.join(HOOK_DLL_NAME)];
    if let Some(parent) = dir.parent() {
        candidates.push(parent.join(HOOK_DLL_NAME));
    }
    candidates.extend(user_folder.map(|folder| folder.join(HOOK_DLL_NAME)));
    candidates
}

/// Hook DLL user folder: the portable data root (`data_root()`) in a portable run, otherwise
/// `%LOCALAPPDATA%\rust-hover-preview` (`BaseDirs::data_local_dir`) — local, not the roaming
/// `%APPDATA%` folder `config.ini` lives in, which a domain profile syncs.
/// `None` when base dirs cannot be resolved.
fn hook_user_folder() -> Option<PathBuf> {
    if let Some(portable) = data_root() {
        return Some(portable.to_path_buf());
    }
    directories::BaseDirs::new().map(|base| base.data_local_dir().join("rust-hover-preview"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_run_with_no_portable_marker_keeps_the_machines_own_folders() {
        // cfg(test) `portable_root()` is always None regardless of any `.portable` marker beside
        // the test binary.
        assert!(data_root().is_none());
        assert!(!portable());
    }

    #[test]
    fn a_verbatim_path_is_turned_round_shortened_and_written_as_a_url() {
        // Separators; verbatim prefix removed so both spellings name the same file.
        assert_eq!(
            forward_slashes(Path::new(r"\\?\E:\Videos\a b.mkv")),
            "E:/Videos/a b.mkv"
        );
        assert_eq!(
            forward_slashes(Path::new(r"\\server\share\a.mkv")),
            "//server/share/a.mkv"
        );

        // URL escaping (` ` -> `%20`); a UNC share keeps its server.
        assert_eq!(
            file_url(Path::new(r"\\?\E:\Videos\a b.mkv")).as_deref(),
            Some("file:///E:/Videos/a%20b.mkv")
        );
        assert_eq!(
            file_url(Path::new(r"\\server\share\a b.mkv")).as_deref(),
            Some("file://server/share/a%20b.mkv")
        );
        // Literal form: same URL without percent-escaping.
        assert_eq!(
            file_url_literal(Path::new(r"E:\Videos\a b.mkv")).as_deref(),
            Some("file:///E:/Videos/a b.mkv")
        );
        // Relative path -> not a URL.
        assert_eq!(file_url(Path::new(r"Videos\a.mkv")), None);
        // Missing path -> no 8.3 spelling.
        assert_eq!(
            short_path(Path::new(r"C:\no such folder\no such file.mkv")),
            None
        );
    }

    /// 8.3 spelling where the volume has one: `Some` shorter form naming the same file. A volume
    /// with 8.3 names disabled (or a missing path) yields `None`, never the plain name back.
    #[test]
    fn a_short_name_is_a_different_spelling_of_the_same_file() {
        let folder = std::env::temp_dir().join("rhp short name probe");
        let _ = std::fs::create_dir_all(&folder);
        let file = folder.join("a long enough file name.mkv");
        if std::fs::write(&file, b"x").is_err() {
            return;
        }
        match short_path(&file) {
            Some(short) => {
                assert!(Path::new(&short).is_file(), "{short} is the same file");
                assert!(
                    short.len() < plain_path(&file).len(),
                    "{short} is a shorter spelling than the name it stands for"
                );
            }
            None => assert_eq!(
                short_path(&file).map(|short| short == plain_path(&file)),
                None,
                "a volume without 8.3 names answers nothing rather than the same name back"
            ),
        }
        let _ = std::fs::remove_dir_all(&folder);
    }

    #[test]
    fn a_verbatim_path_is_read_as_the_spelling_the_shell_will_take() {
        assert_eq!(
            plain_path(Path::new(r"\\?\C:\docs\report.docx")),
            r"C:\docs\report.docx"
        );
        assert_eq!(
            plain_path(Path::new(r"\\?\UNC\server\share\report.docx")),
            r"\\server\share\report.docx"
        );
        // Non-verbatim paths are unchanged.
        assert_eq!(
            plain_path(Path::new(r"C:\docs\report.docx")),
            r"C:\docs\report.docx"
        );
        assert_eq!(
            plain_path(Path::new(r"\\server\share\track.mp3")),
            r"\\server\share\track.mp3"
        );
    }
}
