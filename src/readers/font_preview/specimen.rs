use super::font_tables::{
    collection_face, extract_face, file_stamp, name_strings, path_hash, tables_of, CharacterMap,
};
use crate::config::config::{read_within_budget, DEFAULT_TTC_FACE};
use crate::CONFIG;
use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::SystemTime;

/// Nominal box a font specimen is measured at; `src/ui/preview_window/dimensions.rs::font_box`
/// answers `(SPECIMEN_WIDTH, SPECIMEN_HEIGHT)` once the file parses as a font.
///
/// UNIT: layout/window units (same units a document's own size is in). WHY fixed: a font file holds
/// outlines and names no size; the box is wider than tall for the pangram plus one or two lines.
/// `font_scale` (default `Percent(50)`) names the share of display room it is drawn at
/// (`src/config/config/app_config.rs::font_scale`, applied by `fit_reduced`).
pub const SPECIMEN_WIDTH: u32 = 1500;
pub const SPECIMEN_HEIGHT: u32 = 1000;

/// Specimen lines in fixed order: Latin pangram, then one per script (Japanese, Chinese, Korean,
/// Cyrillic, Greek, Arabic, Hebrew, Thai, Devanagari).
/// CONTRACT: a line is drawn only when the font's `cmap` maps every non-whitespace character of it
/// (`covers`); whole line or nothing, so one missing glyph drops that script's line.
/// WHY: each is its script's pangram-like sample (Japanese iroha; Chinese opening of the Thousand
/// Character Classic; rest are standard pangrams or their openings). Coverage rules:
/// `src/readers/font_preview.rs` module doc.
pub(super) const SAMPLE_LINES: [&str; 10] = [
    "The quick brown fox jumps over the lazy dog.",
    "いろはにほへと ちりぬるを",
    "天地玄黄 宇宙洪荒",
    "다람쥐 헌 쳇바퀴에 타고파",
    "Съешь же ещё этих мягких французских булок да выпей чаю",
    "Ξεσκεπάζω την ψυχοφθόρα βδελυγμία",
    "نص حكيم له سر قاطع وذو شأن عظيم مكتوب على ثوب أخضر ومغلف بجلد أزرق.",
    "דג סקרן שט בים מאוכזב ולפתע מצא חברה",
    "เป็นมนุษย์สุดประเสริฐเลิศคุณค่า กว่าบรรดาฝูงสัตว์เดรัจฉาน",
    "ऋषियों को सताने वाले दुष्ट राक्षसों के राजा रावण का सर्वनाश",
];

/// Maximum characters in the fallback line built from the font's own `cmap` when it covers none of
/// `SAMPLE_LINES`. WHY 32: enough glyphs to judge a face, short enough to stay one line.
const FALLBACK_LINE_CHARACTERS: usize = 32;

/// A font specimen: heading title plus sample lines drawn under it.
/// CONTRACT: `samples[0]` is the headline (first covered `SAMPLE_LINES` entry, else the fallback
/// line); later entries are one per covered script, drawn smaller
/// (`src/engines/webview_preview/pages.rs::specimen_html`).
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct Specimen {
    /// Heading: family and style from the `name` table, else the file stem; collection faces append
    /// ` (N of M)` (1-based).
    pub title: String,
    pub samples: Vec<String>,
    /// Number of faces in the file; > 1 is a collection (`.ttc`), which no page can name a face
    /// inside, so `browser_source` extracts the face to a standalone font.
    pub faces: usize,
    /// Index into the collection's face directory (0-based): the requested face clamped to the last
    /// face the file holds, or `0` for a non-collection. Used by the title (1-based) and by
    /// `browser_source`.
    pub face: usize,
}

/// Specimen for `path` at `configured_face()`; delegates to `probe_face`.
/// CONTRACT: memoized in `SPECIMENS` keyed by `(path, FileVersion, face)`; `None` (not a font) is
/// cached too. Callers: `src/ui/preview_window/dimensions.rs::font_box`,
/// `src/ui/preview_window/load_dispatch.rs` (`PreviewType::Fonts`).
pub fn probe(path: &Path) -> Option<Specimen> {
    probe_face(path, configured_face())
}

/// Specimen for `path` at `face`, a 0-based index into a `.ttc` face directory (ignored for
/// single-face files). Out-of-range `face` clamps to the last face the file holds
/// (`font_tables::collection_tables`).
/// WHY face is in the cache key: faces of one collection are different fonts sharing a file, so an
/// answer read at one is not an answer for another.
pub fn probe_face(path: &Path, face: usize) -> Option<Specimen> {
    let key = FontKey {
        path: path.to_path_buf(),
        version: file_version(path),
        face,
    };

    if let Some(held) = held(&key) {
        return held;
    }

    let specimen = read_specimen(path, face);
    hold(&key, specimen.clone());

    specimen
}

/// 0-based face index requested by `config.ttc_face` (a 1-based, hand-edited `config.ini` key,
/// no tray row; sanitized to `1..=10` by `src/config/config/defaults.rs::sanitize_ttc_face`).
/// CONTRACT: `ttc_face - 1`, saturating at 0; lock failure -> `DEFAULT_TTC_FACE - 1` (0). Read from
/// `CONFIG` on each call so an edit applies on the next hover; clamping to the faces a file
/// actually holds happens in `font_tables::collection_tables` / `collection_face`.
pub fn configured_face() -> usize {
    CONFIG
        .lock()
        .map(|config| config.ttc_face)
        .unwrap_or(DEFAULT_TTC_FACE)
        .saturating_sub(1) as usize
}

/// File to point the WebView2 page at for `path`: `path` itself for a single-face font, else the
/// `specimen.face` of a `.ttc` extracted to a standalone sfnt under `folder/fonts/`.
///
/// ORDER: `collection_face` (reads the collection header for offset + sfnt flavor) -> check the
/// target `<folder>/fonts/<path_hash:016x>-<file_stamp>-<face>.<otf|ttf>` exists and reuse it ->
/// `read_within_budget` -> `extract_face` -> `create_dir_all` + write.
/// CONTRACT: extension `otf` when the face's sfnt version is `OTTO`, else `ttf`; name uses
/// `path_hash` (lowercased-path FNV-1a), `file_stamp` (mtime ms since epoch), and `specimen.face`,
/// so the same face of the same version reuses one file and another face or edit is another file.
/// `folder` is `src/engines/webview_preview/environment.rs::user_data_folder` (`<pid>` per run, or
/// `RHP_WEBVIEW_PROFILE`), swept at next start by `clear_stale_profiles`. `None` on unreadable
/// collection, failed budget read, failed extraction, or create/write error.
pub fn browser_source(path: &Path, specimen: &Specimen, folder: &Path) -> Option<PathBuf> {
    if specimen.faces <= 1 {
        return Some(path.to_path_buf());
    }

    let (offset, flavor) = collection_face(path, specimen.face)?;
    let extension = if flavor == *b"OTTO" { "otf" } else { "ttf" };
    let extracted = folder.join("fonts").join(format!(
        "{:016x}-{}-{}.{extension}",
        path_hash(path),
        file_stamp(path),
        specimen.face
    ));

    if extracted.is_file() {
        return Some(extracted);
    }

    let bytes = read_within_budget(path)?;
    let face = extract_face(&bytes, offset)?;

    std::fs::create_dir_all(extracted.parent()?).ok()?;
    std::fs::write(&extracted, face).ok()?;

    Some(extracted)
}

/// Read a specimen fresh (no cache).
/// `None` on budget-exceeded read, unknown container, missing/unparseable `cmap`, or no sample.
fn read_specimen(path: &Path, face: usize) -> Option<Specimen> {
    let bytes = read_within_budget(path)?;
    let tables = tables_of(&bytes, face)?;

    // Missing/unparseable `cmap` means the font has no characters: nothing to show or check.
    let cmap = tables.cmap.as_deref().and_then(CharacterMap::parse)?;
    let samples = sample_lines(&cmap);

    if samples.is_empty() {
        return None;
    }

    Some(Specimen {
        title: specimen_title(path, tables.name.as_deref(), tables.faces, tables.face),
        samples,
        faces: tables.faces,
        face: tables.face,
    })
}

/// Every `SAMPLE_LINES` entry `cmap` covers (in `SAMPLE_LINES` order), else one fallback line of
/// up to `FALLBACK_LINE_CHARACTERS` drawable `cmap` characters; empty only when the map has no
/// drawable characters.
fn sample_lines(cmap: &CharacterMap) -> Vec<String> {
    let covered: Vec<String> = SAMPLE_LINES
        .iter()
        .filter(|line| covers(cmap, line))
        .map(|line| line.to_string())
        .collect();

    if !covered.is_empty() {
        return covered;
    }

    let characters = cmap.drawable_codes(FALLBACK_LINE_CHARACTERS);

    if characters.is_empty() {
        Vec::new()
    } else {
        vec![characters.into_iter().collect()]
    }
}

/// Whether `cmap` maps every non-whitespace character of `line`.
/// WHY all-or-nothing: WebView2 falls back per glyph, so one missing character would draw that
/// glyph in a system font and mix two fonts in one specimen.
fn covers(cmap: &CharacterMap, line: &str) -> bool {
    line.chars()
        .filter(|character| !character.is_whitespace())
        .all(|character| cmap.maps(character))
}

/// Heading: `family style` from `name` table IDs 1/2 (`name_strings`), else the file stem (or file
/// name); appends ` (N of M)` for a collection (`faces > 1`).
fn specimen_title(path: &Path, name: Option<&[u8]>, faces: usize, face: usize) -> String {
    let named = name
        .and_then(name_strings)
        .map(|(family, style)| match style {
            Some(style) if !style.is_empty() => format!("{family} {style}"),
            _ => family,
        });

    let title = named.unwrap_or_else(|| {
        path.file_stem()
            .or_else(|| path.file_name())
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default()
    });

    if faces > 1 {
        format!("{title} ({} of {faces})", face + 1)
    } else {
        title
    }
}

/// LRU cap for `SPECIMENS`; an evicted entry is re-read on next hover (cache miss, not an error).
const MAX_HELD_SPECIMENS: usize = 32;

/// File identity for a held specimen: last-modified time plus byte length.
#[derive(Clone, PartialEq, Eq, Hash)]
struct FileVersion {
    modified: Option<SystemTime>,
    len: u64,
}

/// Cache key: path + `FileVersion` + 0-based collection face (see `probe_face`).
#[derive(Clone, PartialEq, Eq, Hash)]
struct FontKey {
    path: PathBuf,
    version: FileVersion,
    face: usize,
}

/// Cached result (`None` = not a font) and its LRU stamp.
/// WHY monotonic `tick` counter, not wall clock: eviction order cannot be skewed by clock changes.
struct HeldSpecimen {
    specimen: Option<Specimen>,
    last_used: u64,
}

#[derive(Default)]
struct SpecimenCache {
    entries: HashMap<FontKey, HeldSpecimen>,
    tick: u64,
}

/// Specimens held between hovers, keyed by `FontKey`.
/// CONTRACT: `None` results (not a font) are cached too, so repeat hovers cost no read; cleared by
/// `clear_specimens` (`src/app/away_flush.rs::flush_the_caches`).
static SPECIMENS: Lazy<Mutex<SpecimenCache>> = Lazy::new(|| Mutex::new(SpecimenCache::default()));

/// Cached entry for `key`: outer `None` = miss, `Some(None)` = cached "not a font", `Some(Some)` =
/// cached specimen. Promotes the entry's `last_used` tick.
fn held(key: &FontKey) -> Option<Option<Specimen>> {
    let mut cache = SPECIMENS.lock().ok()?;
    cache.tick += 1;
    let tick = cache.tick;

    let held = cache.entries.get_mut(key)?;
    held.last_used = tick;

    Some(held.specimen.clone())
}

/// Insert/overwrite `key` as most-recently-used, then evict the lowest `last_used` entry until at
/// most `MAX_HELD_SPECIMENS` remain. Lock failure returns without caching.
fn hold(key: &FontKey, specimen: Option<Specimen>) {
    let Ok(mut cache) = SPECIMENS.lock() else {
        return;
    };

    cache.tick += 1;
    let tick = cache.tick;

    cache.entries.insert(
        key.clone(),
        HeldSpecimen {
            specimen,
            last_used: tick,
        },
    );

    while cache.entries.len() > MAX_HELD_SPECIMENS {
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

/// Drop all held specimens, release the map allocation and reset the tick; called by the away
/// flush (`src/app/away_flush.rs::flush_the_caches`). Next hover re-reads and re-parses.
pub(crate) fn clear_specimens() {
    if let Ok(mut cache) = SPECIMENS.lock() {
        cache.entries.clear();
        cache.entries.shrink_to_fit();
        cache.tick = 0;
    }
}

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
mod clear_tests {
    use super::*;

    #[test]
    fn clearing_the_specimens_gives_the_held_fonts_back() {
        let key = FontKey {
            path: PathBuf::from("cleared.ttf"),
            version: FileVersion {
                modified: None,
                len: 0,
            },
            face: 0,
        };
        SPECIMENS.lock().expect("specimens").entries.insert(
            key.clone(),
            HeldSpecimen {
                specimen: None,
                last_used: 1,
            },
        );
        assert!(SPECIMENS
            .lock()
            .expect("specimens")
            .entries
            .contains_key(&key));

        clear_specimens();

        assert!(
            SPECIMENS.lock().expect("specimens").entries.is_empty(),
            "the away flush gives the held specimens back"
        );
    }
}
