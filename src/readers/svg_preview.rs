//! SVG document measurement: name gate (`is_svg_file`) and the size the root element asks to be
//! drawn at (`measure`), for plain `.svg` and gzipped `.svgz`.
//!
//! The app does not draw SVGs. `src/engines/webview_preview.rs` draws a document in its WebView2
//! window through `src/engines/webview_preview/pages.rs::frame_page`, whose full-window `<img>`
//! (`object-fit:contain`) fills the engine box. This module answers only the two questions asked
//! before hand-over:
//! - `is_svg_file`: name-only gate (`svg`/`svgz`, case-insensitive), like the other format gates.
//!   The renderer has the last word on whether the bytes are a document; a non-document `.svg` is
//!   refused by the browser (no preview, never replayed as a metafile;
//!   `src/formats/routing.rs::drawing_of`).
//! - `measure`: root `<svg>` `width`/`height` when both resolve to an absolute CSS length; else
//!   `viewBox` (numbers 3-4 of four); else the 300x150 CSS px default viewport. UNIT: whole CSS
//!   pixels. The layout places the preview from it (`src/ui/preview_window/dimensions.rs::svg_box`
//!   via `src/ui/preview_window/hover_facts.rs::measured_off_the_tick`, and
//!   `src/ui/preview_window/custom_preview.rs::base_size`); it is not the extent of the drawing.
//!
//! Nothing is drawn and nothing is held decoded: a measure is a budgeted read + XML parse.
//! Answers (including "not a document") are cached in-process by path + `FileVersion` (LRU 32;
//! `MEASUREMENTS`), and the layout memoizes boxes separately; both go on the away flush
//! (`src/app/away_flush.rs::flush_the_caches`). Nothing is written to disk.

use crate::config::config::{decode_budget_bytes, read_within_budget};
use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::io::Read;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::SystemTime;

/// Gzip stream magic; `read_document` sniffs bytes, not extension.
const GZIP_MAGIC: [u8; 2] = [0x1f, 0x8b];

/// Fallback viewport for a document with no resolvable size: 300x150 CSS px, the browser
/// default for a replaced element. UNIT: CSS pixels.
const DEFAULT_VIEWPORT_WIDTH: f32 = 300.0;
const DEFAULT_VIEWPORT_HEIGHT: f32 = 150.0;

/// Whether `path` names an SVG document: extension `svg` or `svgz` (gzipped), case-insensitive.
///
/// CONTRACT: name-only, like other format gates; content validity is the renderer's call (see
/// module doc) and is not consulted here.
pub fn is_svg_file(path: &Path) -> bool {
    matches!(
        path.extension()
            .and_then(|extension| extension.to_str())
            .map(str::to_lowercase)
            .as_deref(),
        Some("svg") | Some("svgz")
    )
}

/// The size the document asks to be drawn at, in whole CSS pixels, for laying out its preview.
///
/// CONTRACT: `None` when the file cannot be read within `decode_budget_bytes()`, is not UTF-8,
/// does not parse as XML, or its root element is not `svg` (case-insensitive). Every answer,
/// `None` included, is cached under `path` + `FileVersion`.
pub fn measure(path: &Path) -> Option<(u32, u32)> {
    let key = DocumentKey {
        path: path.to_path_buf(),
        version: file_version(path),
    };

    match held(&key) {
        Some(Held::Measured(width, height)) => return Some((width, height)),
        Some(Held::NotADocument) => return None,
        None => {}
    }

    let size = read_document(path).and_then(|bytes| measure_bytes(&bytes));
    hold(&key, size);

    size
}

/// Read the document bytes for the parse, whole, under `decode_budget_bytes()`.
///
/// CONTRACT: raw file via `read_within_budget`; if the bytes start with `GZIP_MAGIC` (whatever
/// the extension), inflate with `GzDecoder` limited to `budget + 1` bytes — an inflate error or
/// output over `budget` yields `None`.
/// INVARIANT: the cap bounds gzip bombs; a tiny `.svgz` cannot inflate past the decode budget.
fn read_document(path: &Path) -> Option<Vec<u8>> {
    let bytes = read_within_budget(path)?;

    if bytes.starts_with(&GZIP_MAGIC) {
        let budget = decode_budget_bytes();
        let mut document = Vec::new();
        flate2::read::GzDecoder::new(bytes.as_slice())
            .take(budget + 1)
            .read_to_end(&mut document)
            .ok()?;

        if document.len() as u64 > budget {
            return None;
        }

        return Some(document);
    }

    Some(bytes)
}

/// Parse the document and resolve the size its root element asks for.
///
/// ORDER: root tag must be `svg` (case-insensitive); `width` AND `height` both resolving through
/// `length` win; else `viewBox` (`view_box_size`); else the default 300x150 viewport.
/// GOTCHA: one resolvable dimension does not pair with a fallback for the other — both must
/// resolve, or the document falls through to `viewBox`/default. Invalid UTF-8 or XML -> `None`.
fn measure_bytes(bytes: &[u8]) -> Option<(u32, u32)> {
    let text = std::str::from_utf8(bytes).ok()?;
    let document = roxmltree::Document::parse(text).ok()?;
    let root = document.root().first_element_child()?;

    if !root.tag_name().name().eq_ignore_ascii_case("svg") {
        return None;
    }

    let named = (
        root.attribute("width").and_then(length),
        root.attribute("height").and_then(length),
    );

    if let (Some(width), Some(height)) = named {
        return Some((whole_pixels(width), whole_pixels(height)));
    }

    if let Some((width, height)) = root.attribute("viewBox").and_then(view_box_size) {
        return Some((whole_pixels(width), whole_pixels(height)));
    }

    Some((
        whole_pixels(DEFAULT_VIEWPORT_WIDTH),
        whole_pixels(DEFAULT_VIEWPORT_HEIGHT),
    ))
}

/// Parse a CSS length as positive CSS pixels, or `None`.
///
/// Accepts an optional sign, digits/`.` (leading/trailing whitespace trimmed), an optional
/// exponent, then an absolute unit from `unit_scale` (whitespace before the unit allowed).
/// Returns `None` for unparsable numbers, non-finite or `<= 0` results, and relative/unknown
/// units — callers treat that like a missing dimension (fall back to `viewBox`/default).
/// UNIT: CSS pixels at 96 dpi.
fn length(value: &str) -> Option<f32> {
    let value = value.trim();
    let bytes = value.as_bytes();

    let mut end = 0;
    while end < bytes.len()
        && (bytes[end].is_ascii_digit()
            || bytes[end] == b'.'
            || (end == 0 && (bytes[end] == b'+' || bytes[end] == b'-')))
    {
        end += 1;
    }

    // Exponent only when a digit follows: `1e3px` is 1000 px, while `10em` stops at `10` and is
    // rejected as unknown unit `em`.
    if end < bytes.len() && (bytes[end] == b'e' || bytes[end] == b'E') {
        let mut exponent = end + 1;
        if exponent < bytes.len() && (bytes[exponent] == b'+' || bytes[exponent] == b'-') {
            exponent += 1;
        }

        if exponent < bytes.len() && bytes[exponent].is_ascii_digit() {
            while exponent < bytes.len() && bytes[exponent].is_ascii_digit() {
                exponent += 1;
            }
            end = exponent;
        }
    }

    let number: f32 = value[..end].trim().parse().ok()?;
    let pixels = number * unit_scale(value[end..].trim())?;

    (pixels.is_finite() && pixels > 0.0).then_some(pixels)
}

/// CSS pixels per absolute unit at 96 dpi, case-insensitive: `""`/`px` 1, `pt` 4/3, `pc` 16,
/// `in` 96, `mm` 96/25.4, `cm` 96/2.54, `q` 96/25.4/4.
///
/// CONTRACT: `None` for relative units (`%` needs the viewport, `em`/`ex` a font size) and
/// unknown units; the caller then falls back to `viewBox` or the default viewport.
fn unit_scale(unit: &str) -> Option<f32> {
    match unit.to_ascii_lowercase().as_str() {
        "" | "px" => Some(1.0),
        "pt" => Some(4.0 / 3.0),
        "pc" => Some(16.0),
        "in" => Some(96.0),
        "mm" => Some(96.0 / 25.4),
        "cm" => Some(96.0 / 2.54),
        "q" => Some(96.0 / 25.4 / 4.0),
        _ => None,
    }
}

/// Width and height from a `viewBox`: the last two of its four numbers (first two are x/y).
///
/// Splits on whitespace/comma; width and height must be finite and `> 0`.
/// GOTCHA: `filter_map(parse)` silently skips non-numeric tokens, so the 3rd/4th *parseable*
/// numbers are used, not fixed token positions.
fn view_box_size(value: &str) -> Option<(f32, f32)> {
    let numbers: Vec<f32> = value
        .split(|character: char| character.is_whitespace() || character == ',')
        .filter(|number| !number.is_empty())
        .filter_map(|number| number.parse::<f32>().ok())
        .collect();

    let width = *numbers.get(2)?;
    let height = *numbers.get(3)?;

    (width.is_finite() && width > 0.0 && height.is_finite() && height > 0.0)
        .then_some((width, height))
}

/// Round a size to whole pixels, minimum 1 (a 0-pixel box is no preview).
/// UNIT: CSS pixels as `u32`; `f32 as u32` saturates at `u32::MAX`.
fn whole_pixels(value: f32) -> u32 {
    value.round().max(1.0) as u32
}

/// LRU cap on held measurements (32).
/// Eviction drops the entry with the lowest `last_used` tick; a dropped document is simply
/// re-read and re-parsed on its next hover.
const MAX_HELD_MEASUREMENTS: usize = 32;

/// File identity for the cache key: modification time (if reported) + byte length.
/// GOTCHA: a same-length rewrite within the filesystem's mtime granularity keeps the same key
/// and the stale cached size. `metadata` error -> `(None, 0)`; `modified()` error -> `(None, len)`.
#[derive(Clone, PartialEq, Eq, Hash)]
struct FileVersion {
    modified: Option<SystemTime>,
    len: u64,
}

/// Cache key: path + the `FileVersion` the measurement was taken against.
#[derive(Clone, PartialEq, Eq, Hash)]
struct DocumentKey {
    path: PathBuf,
    version: FileVersion,
}

/// Cached outcome for one `DocumentKey`: measured size, or a negative "not a document".
///
/// WHY negative caching: a non-document hovered again costs a map lookup, not a re-read and
/// failed parse — the same shape as `src/readers/pdf_preview.rs::PAGE_DIMENSIONS`, which caches
/// `None`. A rewritten file has a new `FileVersion` and is read again.
#[derive(Clone, Copy)]
enum Held {
    Measured(u32, u32),
    NotADocument,
}

/// A held outcome plus the monotonic `last_used` tick used for LRU eviction (a counter, not a
/// clock, so wall-clock changes cannot reorder eviction).
struct HeldMeasurement {
    held: Held,
    last_used: u64,
}

/// Held measurements map plus the monotonic tick counter.
#[derive(Default)]
struct MeasurementCache {
    entries: HashMap<DocumentKey, HeldMeasurement>,
    tick: u64,
}

/// Process-wide measurement cache.
/// Only sizes/negative marks are held — nothing decoded or parsed; the engine is handed the
/// document file itself, not anything this module parsed.
static MEASUREMENTS: Lazy<Mutex<MeasurementCache>> =
    Lazy::new(|| Mutex::new(MeasurementCache::default()));

/// Look up a held outcome for `key`, promoting its LRU tick; `None` on miss or poisoned lock.
fn held(key: &DocumentKey) -> Option<Held> {
    let mut cache = MEASUREMENTS.lock().ok()?;
    cache.tick += 1;
    let tick = cache.tick;

    let held = cache.entries.get_mut(key)?;
    held.last_used = tick;

    Some(held.held)
}

/// Store `size` (`Some` -> `Measured`, `None` -> `NotADocument`) with a fresh tick, then evict
/// lowest-tick entries while over `MAX_HELD_MEASUREMENTS`. No-op on poisoned lock.
fn hold(key: &DocumentKey, size: Option<(u32, u32)>) {
    let Ok(mut cache) = MEASUREMENTS.lock() else {
        return;
    };

    cache.tick += 1;
    let tick = cache.tick;

    cache.entries.insert(
        key.clone(),
        HeldMeasurement {
            held: match size {
                Some((width, height)) => Held::Measured(width, height),
                None => Held::NotADocument,
            },
            last_used: tick,
        },
    );

    while cache.entries.len() > MAX_HELD_MEASUREMENTS {
        let Some(oldest) = cache
            .entries
            .iter()
            .min_by_key(|(_, held)| held.last_used)
            .map(|(key, _)| key.clone())
        else {
            break;
        };

        cache.entries.remove(&oldest);
    }
}

/// Drop all held measurements and reset the tick; called by the away flush
/// (`src/app/away_flush.rs::flush_the_caches`). The next hover re-reads and re-parses.
pub(crate) fn clear_measurements() {
    if let Ok(mut cache) = MEASUREMENTS.lock() {
        cache.entries.clear();
        cache.entries.shrink_to_fit();
        cache.tick = 0;
    }
}

/// Read `path`'s metadata into a `FileVersion`; missing/unreadable metadata maps to `(None, 0)`.
fn file_version(path: &Path) -> FileVersion {
    match std::fs::metadata(path) {
        Ok(metadata) => FileVersion {
            modified: metadata.modified().ok(),
            len: metadata.len(),
        },
        Err(_) => FileVersion {
            modified: None,
            len: 0,
        },
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use flate2::write::GzEncoder;
    use flate2::Compression;
    use std::io::Write;
    use std::path::PathBuf;

    /// Write a fixture under this module's own temp folder so parallel tests cannot delete
    /// each other's files.
    fn fixture(name: &str, contents: &[u8]) -> PathBuf {
        let folder = std::env::temp_dir().join("rust-hover-preview-svg-tests");
        std::fs::create_dir_all(&folder).expect("a test folder");
        let path = folder.join(name);
        std::fs::write(&path, contents).expect("a written file");
        path
    }

    #[test]
    fn claims_the_names_an_svg_goes_by() {
        for name in ["drawing.svg", "drawing.SVG", "drawing.svgz"] {
            assert!(is_svg_file(Path::new(name)), "{name}");
        }

        for name in ["drawing.png", "drawing.svg.txt", "svg"] {
            assert!(!is_svg_file(Path::new(name)), "{name}");
        }
    }

    #[test]
    fn measures_the_size_the_document_asks_for() {
        let path = fixture(
            "sized.svg",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="40" height="24"/>"#,
        );

        assert_eq!(measure(&path), Some((40, 24)));
        let _ = std::fs::remove_file(&path);
    }

    /// A rewritten file gets a new `FileVersion` key and is measured again.
    #[test]
    fn a_revised_document_is_measured_again() {
        let path = fixture(
            "revised.svg",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>"#,
        );
        assert_eq!(measure(&path), Some((10, 10)));

        // Different length too, so the key changes regardless of filesystem mtime granularity.
        std::fs::write(
            &path,
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="120" height="80"/>"#,
        )
        .expect("a rewritten document");

        assert_eq!(measure(&path), Some((120, 80)));
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn measures_a_relative_size_by_its_view_box() {
        let path = fixture(
            "viewbox.svg",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="100%" height="100%" viewBox="0 0 32 8"/>"#,
        );

        assert_eq!(measure(&path), Some((32, 8)));
        let _ = std::fs::remove_file(&path);
    }

    /// `viewBox` takes comma or whitespace separators; the size is numbers 3-4, not 1-2.
    #[test]
    fn reads_a_view_box_written_with_commas() {
        let path = fixture(
            "commas.svg",
            br#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="10,20,64,48"/>"#,
        );

        assert_eq!(measure(&path), Some((64, 48)));
        let _ = std::fs::remove_file(&path);
    }

    /// Absolute units (`mm`, `in`) convert to CSS pixels at 96 dpi and round to whole pixels.
    #[test]
    fn reads_a_size_written_in_a_unit() {
        let path = fixture(
            "units.svg",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="10mm" height="1in"/>"#,
        );

        // 10 mm = 37.8 px at 96 dpi -> 38; 1 in = 96 px.
        assert_eq!(measure(&path), Some((38, 96)));
        let _ = std::fs::remove_file(&path);
    }

    /// No size, or relative units (`%`, `em`, `ex`), fall back to the 300x150 default viewport.
    #[test]
    fn measures_a_document_with_no_resolvable_size_at_the_default_viewport() {
        for (name, contents) in [
            (
                "unsized.svg",
                br#"<svg xmlns="http://www.w3.org/2000/svg"><rect/></svg>"#.as_slice(),
            ),
            (
                "relative.svg",
                br#"<svg xmlns="http://www.w3.org/2000/svg" width="100%" height="100%"/>"#
                    .as_slice(),
            ),
            (
                "font-relative.svg",
                br#"<svg xmlns="http://www.w3.org/2000/svg" width="4em" height="2ex"/>"#.as_slice(),
            ),
        ] {
            let path = fixture(name, contents);
            assert_eq!(measure(&path), Some((300, 150)), "{name}");
            let _ = std::fs::remove_file(&path);
        }
    }

    /// Zero/negative dimensions are rejected by `length`, so `viewBox` answers instead.
    #[test]
    fn refuses_a_size_that_is_not_a_size() {
        let path = fixture(
            "not-a-size.svg",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="0" height="-4" viewBox="0 0 12 6"/>"#,
        );

        assert_eq!(measure(&path), Some((12, 6)));
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn a_gzipped_document_is_the_same_document() {
        let mut encoder = GzEncoder::new(Vec::new(), Compression::default());
        encoder
            .write_all(br#"<svg xmlns="http://www.w3.org/2000/svg" width="20" height="10"/>"#)
            .expect("a written document");
        let path = fixture(
            "compressed.svgz",
            &encoder.finish().expect("a finished stream"),
        );

        assert_eq!(measure(&path), Some((20, 10)));
        let _ = std::fs::remove_file(&path);
    }

    #[test]
    fn a_file_that_is_not_a_document_reports_nothing() {
        for (name, contents) in [
            ("not-a-document.svg", b"just some bytes".as_slice()),
            (
                "not-an-svg-root.svg",
                br#"<html><body>a page</body></html>"#.as_slice(),
            ),
        ] {
            let path = fixture(name, contents);

            assert_eq!(measure(&path), None, "{name}");
            let _ = std::fs::remove_file(&path);
        }
    }

    #[test]
    fn clearing_the_measurements_gives_the_held_documents_back() {
        let path = fixture(
            "cleared-measurements.svg",
            br#"<svg xmlns="http://www.w3.org/2000/svg" width="40" height="24"/>"#,
        );
        assert_eq!(measure(&path), Some((40, 24)));
        assert!(!MEASUREMENTS
            .lock()
            .expect("svg measurements")
            .entries
            .is_empty());

        clear_measurements();

        assert!(MEASUREMENTS
            .lock()
            .expect("svg measurements")
            .entries
            .is_empty());
        let _ = std::fs::remove_file(&path);
    }
}
