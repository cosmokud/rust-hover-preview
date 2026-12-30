//! First plate of a comic container (`.cbz` zip, `.cbr` rar, `.cbc` Calibre zip), read directly.
//!
//! WHY: the Calibre engine converts a comic by unpacking the archive and re-encoding every plate
//! into a PDF (minutes and ~100 MB for a large comic; see
//! `src/formats/lists/built_ins.rs::DEFAULT_EBOOK_EXTENSIONS`), whereas a hover needs one
//! picture: the archive table of contents is read for names only, then the chosen entry is
//! inflated, decoded and drawn. Nothing is written to disk; `entry_bytes` reads the member under
//! `decode_budget_bytes()`, the same ceiling every container reader uses
//! (`src/readers/archive_listing.rs::entry_bytes`, `src/readers/project_image.rs`).
//!
//! Plate selection (`first_page_name`):
//! - `is_page_name`: extension after the last `.` must be in `PAGE_NAMES` (lowercased), and the
//!   entry path must not contain `MACOSX_FOLDER` (`__MACOSX`, macOS resource forks). Directory
//!   and encrypted entries are skipped by the caller filter.
//! - `natural_order`: digit runs compare numerically (leading zeros ignored; shorter digit run
//!   first on equal value, so `2.jpg` < `02.jpg` < `10.jpg`); all other chars compare after
//!   `to_ascii_lowercase`. This picks the first plate by page number, not archive position.
//! - `.cbc` (Calibre): treated as a flat zip of plate entries in per-comic folders; `comics.txt`
//!   is never read, and a `.cbc` that holds whole `.cbz`/`.cbr` files instead of plates yields no
//!   preview. Plates in
//!   formats only the Windows codec can decode (`webp`, `avif`, `heic`, `jxl`) are deliberately
//!   absent from `PAGE_NAMES` because those decoders take paths, not member bytes; see `TODO.md`
//!   ("Unsupported Comic Formats").
//!
//! NOT DONE (deliberate): a two-page spread is drawn whole, never split; nothing is rewritten.
//! This module caches only `DIMENSIONS` (the first plate's size, not pixels); the archive listing
//! is cached separately in `src/readers/archive_listing.rs::LISTINGS`, and each hover re-decodes
//! the plate (`dimensions`). `clear_dimensions` is called by the away flush
//! (`src/app/away_flush.rs::flush_the_caches`).
//!
//! XREF: `src/readers/archive_listing.rs::{listing_for, entry_bytes}`,
//! `src/ui/preview_window/load.rs::load_comic_page`,
//! `src/ui/preview_window/dimensions.rs::comic_box`.

use crate::config::config::image_decode_limits;
use crate::readers::archive_listing;
use once_cell::sync::Lazy;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::SystemTime;

/// Lowercase, dot-less extensions accepted as a comic plate.
///
/// Curated for comics (no `psd`, `exr`, ...), and limited to formats the `image` crate decodes
/// from in-memory bytes: `webp`, `avif`, `heic` and `jxl` are deliberately absent because those
/// decoders take a file path rather than a member buffer (`TODO.md`, "Unsupported Comic
/// Formats").
const PAGE_NAMES: &[&str] = &[
    "bmp", "gif", "jfif", "jpe", "jpeg", "jpg", "png", "tif", "tiff",
];

/// macOS resource-fork path fragment rejected by `is_page_name`; matched anywhere in an entry's
/// path (not only as the leading folder), since those entries shadow the real plates.
const MACOSX_FOLDER: &str = "__MACOSX";

/// Entry cap of `DIMENSIONS` (`crate::cache::BoundedCache`, true LRU eviction).
const DIMENSION_CACHE_MAX_ENTRIES: usize = 512;

/// Cache key for a plate size: path, modification time and byte length (`modified: None`,
/// `len: 0` when metadata fails). Re-saving the comic (e.g. adding a volume) changes the key, so
/// the old first plate's size is not reused.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
struct DimensionKey {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
}

/// First plate size per comic version; `None` caches "container has no plate" so a plate-less or
/// unreadable file is not re-opened on every hover.
type DimensionCache = crate::cache::BoundedCache<DimensionKey, Option<(u32, u32)>>;

static DIMENSIONS: Lazy<Mutex<DimensionCache>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(DIMENSION_CACHE_MAX_ENTRIES)));

/// Drops all held plate sizes; called by the away flush
/// (`src/app/away_flush.rs::flush_the_caches`).
pub(crate) fn clear_dimensions() {
    if let Ok(mut cache) = DIMENSIONS.lock() {
        cache.clear();
    }
}

/// Pixel size (`width`, `height`) of the comic's first plate, parsed from the plate's image header
/// (`into_dimensions`), not a full decode.
///
/// CONTRACT: memoized in `DIMENSIONS` under `dimension_key(path)`; `None` answers are cached too,
/// so a plate-less or unreadable container is not re-listed on each hover.
pub fn dimensions(path: &Path) -> Option<(u32, u32)> {
    let key = dimension_key(path);
    if let Ok(mut cache) = DIMENSIONS.lock() {
        if let Some(cached) = cache.get(&key) {
            return *cached;
        }
    }

    let dimensions = probe_dimensions(path);
    remember_dimensions(key, dimensions);

    dimensions
}

/// First plate of the comic decoded and resampled to exactly `width` x `height` BGRA, top-down,
/// 4 bytes per texel (`src/ui/preview_window/picture_resize.rs::resize_picture_to_bgra`).
///
/// CONTRACT: `None` if either dimension is 0, the container has no plate, the entry is missing or
/// over `decode_budget_bytes()`, or the image reader limits/decode fail
/// (`src/config/config/defaults.rs::image_decode_limits`).
pub fn decode(path: &Path, width: u32, height: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 {
        return None;
    }

    let name = first_page_name(path)?;
    let bytes = archive_listing::entry_bytes(path, &name)?;

    let mut reader = image::ImageReader::new(std::io::Cursor::new(&bytes))
        .with_guessed_format()
        .ok()?;
    reader.limits(image_decode_limits());
    let plate = reader.decode().ok()?;

    Some(crate::ui::preview_window::resize_picture_to_bgra(
        &plate, width, height,
    ))
}

/// Name of the first plate in the archive's table of contents (`listing_for(path, None)`), chosen
/// by `is_page_name` then `natural_order`; `None` if no entry qualifies.
///
/// Public for the diagnostic probe (`src/ui/preview_window/tests/engine_probes.rs`): answers
/// whether a comic has a plate without decoding anything.
pub fn first_page_name(path: &Path) -> Option<String> {
    let listing = archive_listing::listing_for(path, None)?;

    listing
        .entries
        .iter()
        .filter(|entry| !entry.is_dir && !entry.encrypted && is_page_name(&entry.name))
        .map(|entry| entry.name.as_str())
        .min_by(|left, right| natural_order(left, right))
        .map(str::to_string)
}

/// Whether an entry name is a plate: no `MACOSX_FOLDER` substring anywhere in the path, and the
/// extension after the last `.` (lowercased) is in `PAGE_NAMES`.
///
/// The directory/encrypted filter is in `first_page_name`, not here.
fn is_page_name(name: &str) -> bool {
    if name.contains(MACOSX_FOLDER) {
        return false;
    }

    let Some((_, extension)) = name.rsplit_once('.') else {
        return false;
    };

    PAGE_NAMES.contains(&extension.to_lowercase().as_str())
}

/// Total order for picking the first plate: digit runs compare by numeric value, every other
/// character compares by `to_ascii_lowercase` (ASCII-only case folding).
///
/// WHY: writers pad page numbers to different widths, so plain lexicographic order puts `10.jpg`
/// before `2.jpg`. Leading zeros are ignored for the value (`2` == `02`); on equal value the
/// shorter digit run sorts first (`2` < `02`), and both runs are consumed so comparison resumes
/// after the numbers.
fn natural_order(left: &str, right: &str) -> std::cmp::Ordering {
    use std::cmp::Ordering;

    let mut left = left.chars().peekable();
    let mut right = right.chars().peekable();

    loop {
        match (left.next(), right.next()) {
            (None, None) => return Ordering::Equal,
            (None, Some(_)) => return Ordering::Less,
            (Some(_), None) => return Ordering::Greater,
            (Some(left_char), Some(right_char)) => {
                let ordered = if left_char.is_ascii_digit() && right_char.is_ascii_digit() {
                    compare_number(&mut left, &mut right, left_char, right_char)
                } else {
                    let left_char = left_char.to_ascii_lowercase();
                    let right_char = right_char.to_ascii_lowercase();

                    if left_char == right_char {
                        continue;
                    }

                    left_char.cmp(&right_char)
                };

                if ordered != Ordering::Equal {
                    return ordered;
                }
            }
        }
    }
}

/// Compares two digit runs whose first characters were already taken from the char iterators;
/// consumes both runs to the end of their digits so the caller resumes after the numbers.
///
/// Numeric value compares by trimmed length then lexicographically; equal values tiebreak on
/// `left_digits.len()` vs `right_digits.len()` (shorter spelling first).
fn compare_number(
    left: &mut std::iter::Peekable<std::str::Chars<'_>>,
    right: &mut std::iter::Peekable<std::str::Chars<'_>>,
    left_first: char,
    right_first: char,
) -> std::cmp::Ordering {
    use std::cmp::Ordering;

    let mut left_digits = left_first.to_string();
    let mut right_digits = right_first.to_string();

    while left.peek().is_some_and(char::is_ascii_digit) {
        left_digits.push(left.next().unwrap_or_default());
    }
    while right.peek().is_some_and(char::is_ascii_digit) {
        right_digits.push(right.next().unwrap_or_default());
    }

    // A leading zero is padding rather than a digit of the number: `2` and `02` are the same
    // numeric value, and the shorter spelling comes first.
    let left_number = left_digits.trim_start_matches('0');
    let right_number = right_digits.trim_start_matches('0');

    match left_number.len().cmp(&right_number.len()) {
        Ordering::Equal => match left_number.cmp(right_number) {
            Ordering::Equal => left_digits.len().cmp(&right_digits.len()),
            ordered => ordered,
        },
        ordered => ordered,
    }
}

/// First plate's pixel size: `first_page_name` -> `entry_bytes` -> header-only `picture_dimensions`.
fn probe_dimensions(path: &Path) -> Option<(u32, u32)> {
    let name = first_page_name(path)?;
    let bytes = archive_listing::entry_bytes(path, &name)?;

    picture_dimensions(&bytes)
}

/// Header-only pixel size of an image in memory (`image::ImageReader::into_dimensions`).
fn picture_dimensions(bytes: &[u8]) -> Option<(u32, u32)> {
    image::ImageReader::new(std::io::Cursor::new(bytes))
        .with_guessed_format()
        .ok()?
        .into_dimensions()
        .ok()
}

/// Builds the `DimensionKey` for `path`; metadata failure yields `modified: None`, `len: 0`.
fn dimension_key(path: &Path) -> DimensionKey {
    let metadata = std::fs::metadata(path).ok();

    DimensionKey {
        path: path.to_path_buf(),
        modified: metadata
            .as_ref()
            .and_then(|metadata| metadata.modified().ok()),
        len: metadata.map(|metadata| metadata.len()).unwrap_or(0),
    }
}

/// Stores `dimensions` (including `None`) in `DIMENSIONS` under `key`.
fn remember_dimensions(key: DimensionKey, dimensions: Option<(u32, u32)>) {
    if let Ok(mut cache) = DIMENSIONS.lock() {
        cache.insert(key, dimensions);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use image::ImageEncoder;
    use std::io::Write;

    /// Writes a stored (uncompressed) zip of `members` in the given order; fixtures test plate
    /// selection, not compression.
    fn write_comic(path: &Path, members: &[(&str, Vec<u8>)]) {
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        let mut writer = zip::ZipWriter::new(std::fs::File::create(path).expect("a zip to write"));

        for (name, bytes) in members {
            writer.start_file(*name, options).expect("a member");
            writer.write_all(bytes).expect("bytes");
        }

        writer.finish().expect("a finished zip");
    }

    fn plate(width: u32, height: u32) -> Vec<u8> {
        let mut bytes = Vec::new();
        image::codecs::bmp::BmpEncoder::new(&mut bytes)
            .write_image(
                &vec![0u8; (width * height * 3) as usize],
                width,
                height,
                image::ExtendedColorType::Rgb8,
            )
            .expect("a bitmap");

        bytes
    }

    /// First plate is chosen by sorted name, not archive position: `ComicInfo.xml` is not a page,
    /// `__MACOSX/000.jpg` is rejected as a resource fork, and `1.bmp` beats `2.bmp`/`10.bmp`;
    /// `dimensions` returns that plate's own size.
    #[test]
    fn reads_the_first_plate_by_name_rather_than_by_position() {
        let path = std::env::temp_dir().join("rust-hover-preview-comic-order.zip");

        write_comic(
            &path,
            &[
                ("ComicInfo.xml", b"<ComicInfo/>".to_vec()),
                ("__MACOSX/000.jpg", plate(9, 9)),
                ("10.bmp", plate(10, 10)),
                ("2.bmp", plate(2, 2)),
                ("1.bmp", plate(1, 1)),
            ],
        );

        assert_eq!(
            first_page_name(&path).as_deref(),
            Some("1.bmp"),
            "the first plate is the first number, not the first member and not the resource fork"
        );
        assert_eq!(
            dimensions(&path),
            Some((1, 1)),
            "and the size read is that plate's own"
        );

        std::fs::remove_file(&path).ok();
    }

    /// A container with no plate (`comics.txt`, `readme.txt`, a directory) returns `None` from
    /// `first_page_name` and `dimensions`, with no decoder started.
    #[test]
    fn answers_nothing_for_a_box_of_something_else() {
        let path = std::env::temp_dir().join("rust-hover-preview-comic-none.zip");

        write_comic(
            &path,
            &[
                ("comics.txt", b"chapter one\nchapter two\n".to_vec()),
                ("readme.txt", b"a folder of notes\n".to_vec()),
                ("info/", b"".to_vec()),
            ],
        );

        assert_eq!(first_page_name(&path), None);
        assert_eq!(dimensions(&path), None);

        std::fs::remove_file(&path).ok();
    }

    /// `natural_order`: numeric digit runs, leading-zero padding ignored, shorter spelling first on
    /// equal value, chapter directory compared before the plate inside it, ASCII case-insensitive.
    #[test]
    fn counts_the_numbers_in_a_name_rather_than_spelling_them() {
        let mut names = vec!["10.jpg", "2.jpg", "1.jpg", "02.jpg", "100.jpg", "000.jpg"];
        names.sort_by(|left, right| natural_order(left, right));

        assert_eq!(
            names,
            vec!["000.jpg", "1.jpg", "2.jpg", "02.jpg", "10.jpg", "100.jpg"],
            "a plate is the number in its name, and padding is not a bigger number"
        );

        // A comic written in chapters is ordered by the chapter first, and by the number inside it
        // second, which is what comparing the whole name does.
        let mut chapters = vec!["ch10/001.jpg", "ch2/010.jpg", "ch2/2.jpg", "ch1/001.jpg"];
        chapters.sort_by(|left, right| natural_order(left, right));

        assert_eq!(
            chapters,
            vec!["ch1/001.jpg", "ch2/2.jpg", "ch2/010.jpg", "ch10/001.jpg"],
            "a chapter is a number too, and the plates inside it come after their own chapter"
        );

        assert_eq!(
            natural_order("Chapter/1.jpg", "chapter/01.jpg"),
            std::cmp::Ordering::Less,
            "a name is written by whoever scanned it, so it is compared without case"
        );
    }

    #[test]
    fn clearing_the_dimensions_gives_the_held_comics_back() {
        let key = dimension_key(Path::new("cleared.cbz"));
        DIMENSIONS
            .lock()
            .expect("comic dimensions")
            .insert(key.clone(), Some((120, 180)));
        assert!(DIMENSIONS
            .lock()
            .expect("comic dimensions")
            .get(&key)
            .is_some());

        clear_dimensions();

        assert!(
            DIMENSIONS
                .lock()
                .expect("comic dimensions")
                .get(&key)
                .is_none(),
            "the away flush gives the measured comic sizes back"
        );
    }
}
