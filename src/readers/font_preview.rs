//! Font previews: coverage-checked specimen lines from the font's `cmap`, plus the browser source
//! path for the WebView2 font page.
//!
//! No rasterizer, shaping stack or glyph-outline parser lives in this binary: WebView2 draws the font in a
//! page of this app's own through `@font-face`
//! (`src/engines/webview_preview/pages.rs::font_page`), and reads all five shapes — TrueType, CFF,
//! WOFF, WOFF2, TTC collection.
//!
//! Coverage check (`src/readers/font_preview/specimen.rs::sample_lines`): WebView2 falls back per
//! glyph silently, so a specimen line is drawn only when the font's `cmap` maps every
//! non-whitespace character of it (`covers`). All ten `SAMPLE_LINES` the font covers are drawn
//! (Latin pangram first when covered, then Japanese, Chinese, Korean, Cyrillic, Greek, Arabic,
//! Hebrew, Thai, Devanagari). GOTCHA: only when the font covers none of the ten lines is the
//! specimen built from its own `cmap` — the first `FALLBACK_LINE_CHARACTERS` (32) drawable chars
//! in `cmap` order (`CharacterMap::drawable_codes`, private-use included for icon fonts); a font
//! with no drawable chars returns `None`.
//!
//! Cost/storage: `read_within_budget` reads the file whole under `decode_budget_bytes()`;
//! `tables_of` extracts only `cmap` and `name`. WOFF inflates each needed table with zlib (`inflate`,
//! stored-whole tables copied as-is); WOFF2 keeps one Brotli stream and decompresses only up to
//! the last needed table, bounded by the budget (`decompress`). Nothing is rasterized and no
//! outline is parsed. Specimens are memoized in `SPECIMENS` keyed by `(path, FileVersion{modified,
//! len}, face)` with LRU cap `MAX_HELD_SPECIMENS` = 32; `None` answers are cached too (same shape
//! as `src/readers/svg_preview.rs` measurement cache).
//!
//! Disk: only a `.ttc` face is written out — a page cannot name a face inside a collection, so
//! `specimen::browser_source` extracts `specimen.face` as a standalone sfnt to
//! `<user_data_folder>/fonts/<path_hash:016x>-<file_stamp>-<face>.<otf|ttf>`, where the profile
//! folder is `src/engines/webview_preview/environment.rs::user_data_folder` (per-run `<pid>`, or
//! `RHP_WEBVIEW_PROFILE`); stale profile folders are swept by `clear_stale_profiles` at next
//! start.

mod font_tables;
mod specimen;

pub use specimen::*;

#[cfg(test)]
use font_tables::{tables_of, CharacterMap, WOFF2_KNOWN_TAGS};
#[cfg(test)]
use specimen::SAMPLE_LINES;
#[cfg(test)]
use std::path::PathBuf;

#[cfg(test)]
mod tests;
