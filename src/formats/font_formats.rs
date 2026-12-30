//! Font-file name check for the WebView2 engine: `is_font_file` answers from the `[font]` list
//! only, without opening the file.
//!
//! `is_font_file` reads `lists::FONT` (`src/formats/lists/list_store.rs`; default
//! `DEFAULT_FONT_EXTENSIONS` = `otf,ttc,ttf,woff,woff2` in `src/formats/lists/built_ins.rs`) plus
//! `config.excludes`. It stays a module rather than a `routing` re-export for its three
//! `src/engines/webview_preview` call sites: `api::draws`, `host::Host::show` (collection face)
//! and `host::Host::navigate` (font page).
//!
//! WHY name-only: the hover gate asks this of every item the pointer touches, and a cloud
//! placeholder must be answerable from its directory entry without opening it — opening starts
//! the download (`src/shell/cloud_files.rs`). What the file holds (TrueType/CFF outline,
//! collection, WOFF/WOFF2) is parsed later by `src/readers/font_preview.rs` (character map and
//! `name` tables for the specimen); the browser engine draws all five.

use crate::formats::lists;
use crate::CONFIG;
use std::path::Path;

/// Whether the `[font]` list claims `path` and `path` is not excluded; does NOT check whether
/// the `Fonts` kind is switched on (`PreviewType::Fonts::enabled_in`).
///
/// Locks `crate::CONFIG` itself (`src/main.rs::CONFIG`, `Lazy<Mutex<AppConfig>>`); a poisoned
/// lock -> `false`. A caller already holding an `AppConfig` should use
/// `crate::formats::routing::named_as(path, config, PreviewType::Fonts)` instead of taking the
/// lock again.
pub fn is_font_file(path: &Path) -> bool {
    CONFIG
        .lock()
        .map(|config| !config.excludes(path) && lists::FONT.claims(path, &config))
        .unwrap_or(false)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The `[font]` list matches names as the list is written, asked with `AppConfig::default()`
    /// rather than [`is_font_file`] so a developer's `config.ini` cannot change the result.
    ///
    /// Last negative case (a file named `ttf`, i.e. whose whole name is an extension): no
    /// extension at all (`text_formats::lookup_extension` `None`), so it must not be claimed.
    /// `eot` is not in the default list; `ttc`/`otf`/`woff2` match case-insensitively.
    #[test]
    fn matches_names_the_way_the_list_writes_them() {
        let config = crate::config::config::AppConfig::default();

        for name in [
            r"C:\fonts\Inter-Regular.woff2",
            r"C:\fonts\NotoSansJP.OTF",
            r"C:\fonts\msgothic.ttc",
            r"C:\fonts\body.otf",
        ] {
            assert!(
                lists::FONT.claims(std::path::Path::new(name), &config),
                "`{name}` is one of the five formats the specimen can be given"
            );
        }

        for name in [
            r"C:\fonts\readme.txt",
            r"C:\fonts\photo.png",
            r"C:\fonts\Inter-Regular.eot",
            r"C:\fonts\ttf",
        ] {
            assert!(
                !lists::FONT.claims(std::path::Path::new(name), &config),
                "`{name}` is not one of them"
            );
        }
    }
}
