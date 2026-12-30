//! Project containers (Krita `.kra`, OpenRaster `.ora`, Procreate and similar zip
//! containers) read for the picture of the whole document they already hold.
//!
//! A preview is neither drawn nor composited: `PREVIEW_MEMBERS` names the flattened
//! document or file-manager thumbnail the application saved, and the first name present
//! is decoded. Krita/OpenRaster write `mergedimage.png`; OpenRaster's thumbnail is
//! `Thumbnails/thumbnail.png`; Procreate's is `QuickLook/Thumbnail.png`; generic fallback
//! names cover containers without a format-defined path.
//!
//! ORDER: a container holding both prefers the flattened document by name
//! (`PREVIEW_MEMBERS` order), never by zip entry order. A container holding only a
//! thumbnail is still read: the thumbnail is small and `load_design_preview` lays previews
//! out at the design scale, so `Fit to Screen` enlarges it (XREF:
//! `src/ui/preview_window/load.rs::load_design_preview`,
//! `src/ui/preview_window/pixels.rs::scale_dimensions`).
//!
//! CONTRACT: a container with none of the `PREVIEW_MEMBERS` names (or an unreadable zip,
//! or a member that fails to decode) returns `None` (no preview). Nothing is unpacked to
//! disk: `decode` inflates one member into memory under `decode_budget_bytes()`;
//! `probe_dimensions` inflates at most `DIMENSION_PROBE_BYTES`.

use crate::config::config::{decode_budget_bytes, image_decode_limits};
use once_cell::sync::Lazy;
use std::fs::File;
use std::io::Read;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::SystemTime;
use zip::ZipArchive;

/// Preview member names in preference order, highest worth first.
///
/// ORDER: `mergedimage.png` (flattened document at document resolution) wins over every
/// thumbnail, whatever the zip entry order (`preview_member` asks names in this order,
/// not the archive's). Then format-fixed thumbnails (`Thumbnails/thumbnail.png`,
/// `QuickLook/Thumbnail.png`), then generic fallback names (`previews/preview.png`,
/// `thumbnail.png`, `preview.png`).
/// CONTRACT: compared ASCII case-insensitively (`eq_ignore_ascii_case`); zip member paths
/// use `/`.
const PREVIEW_MEMBERS: &[&str] = &[
    // Flattened document at document resolution.
    "mergedimage.png",
    // Application-written file-manager thumbnails (format-fixed names).
    "Thumbnails/thumbnail.png",
    "QuickLook/Thumbnail.png",
    // Generic fallback names.
    "previews/preview.png",
    "thumbnail.png",
    "preview.png",
];

/// Member bytes inflated to read a picture's size from its header (`probe_dimensions`).
/// UNIT: bytes (1 MiB). PNG/BMP state the size in their first bytes, JPEG a little
/// further in; bounding the read keeps a huge member from being inflated just to measure
/// it.
const DIMENSION_PROBE_BYTES: u64 = 1 << 20;

/// LRU capacity of `DIMENSIONS` (entries); `src/cache.rs::BoundedCache` evicts the
/// least-recently-used entry on overflow.
const DIMENSION_CACHE_MAX_ENTRIES: usize = 512;

/// Cache key: path + file version (`modified`, `len`). A re-saved container is another
/// document with another preview, so it must not hit the old size. On `metadata` failure
/// `modified` is `None` and `len` is 0 (path alone still keys the entry).
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
struct DimensionKey {
    path: PathBuf,
    modified: Option<SystemTime>,
    len: u64,
}

/// Size cache keyed by `DimensionKey`; `None` memoizes "no preview member / unreadable
/// container" so a container this reader has no answer for is not re-opened every hover.
type DimensionCache = crate::cache::BoundedCache<DimensionKey, Option<(u32, u32)>>;

/// Lazy LRU cache of measured container sizes; cleared by `clear_dimensions` on away flush.
static DIMENSIONS: Lazy<Mutex<DimensionCache>> =
    Lazy::new(|| Mutex::new(crate::cache::BoundedCache::new(DIMENSION_CACHE_MAX_ENTRIES)));

/// Drop every held size; called by the away flush
/// (`src/app/away_flush.rs::flush_the_caches`) so the next hover re-opens and re-measures
/// each container.
pub(crate) fn clear_dimensions() {
    if let Ok(mut cache) = DIMENSIONS.lock() {
        cache.clear();
    }
}

/// Size `(width, height)` of the picture `path` holds a preview of, read from the member
/// header (`probe_dimensions`) and cached per `DimensionKey` (including `None`).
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

/// Decode `path`'s preview member into a `width` × `height` BGRA frame, top-down, 4
/// bytes/pixel (`src/ui/preview_window/picture_resize.rs::resize_picture_to_bgra`).
/// CONTRACT: `width == 0 || height == 0` -> `None`; member bytes decoded under
/// `image_decode_limits()` (`max_alloc = decode_budget_bytes()`); any zip/read/decode
/// failure -> `None`.
pub fn decode(path: &Path, width: u32, height: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 {
        return None;
    }

    let mut archive = ZipArchive::new(File::open(path).ok()?).ok()?;
    let index = preview_member(&mut archive)?;
    let bytes = member_bytes(&mut archive, index)?;

    let mut reader = image::ImageReader::new(std::io::Cursor::new(&bytes))
        .with_guessed_format()
        .ok()?;
    reader.limits(image_decode_limits());
    let picture = reader.decode().ok()?;

    Some(crate::ui::preview_window::resize_picture_to_bgra(
        &picture, width, height,
    ))
}

/// Picture size from the member's own header (`image::ImageReader::into_dimensions`),
/// without decoding pixels. Reads at most `DIMENSION_PROBE_BYTES` inflated header bytes.
fn probe_dimensions(path: &Path) -> Option<(u32, u32)> {
    let mut archive = ZipArchive::new(File::open(path).ok()?).ok()?;
    let index = preview_member(&mut archive)?;
    let entry = archive.by_index(index).ok()?;

    let take = entry.size().min(DIMENSION_PROBE_BYTES);
    let mut header = Vec::new();
    entry.take(take).read_to_end(&mut header).ok()?;

    let reader = image::ImageReader::new(std::io::Cursor::new(&header))
        .with_guessed_format()
        .ok()?;

    reader.into_dimensions().ok()
}

/// Index of the highest-priority preview member present in `archive`, per
/// `PREVIEW_MEMBERS` order; `None` when none of those names is present.
///
/// ORDER: names are asked in `PREVIEW_MEMBERS` order, not archive order — an OpenRaster
/// zip written alphabetically lists `Thumbnails/...` before `mergedimage.png`, and name
/// order keeps the flattened document the one decoded.
/// GOTCHA: `by_index_raw` reads only the central-directory name (no decompression); match
/// is ASCII case-insensitive; for duplicate names the first archive index for a candidate
/// wins.
fn preview_member(archive: &mut ZipArchive<File>) -> Option<usize> {
    let count = archive.len();

    for candidate in PREVIEW_MEMBERS {
        for index in 0..count {
            let found = archive
                .by_index_raw(index)
                .map(|entry| entry.name().eq_ignore_ascii_case(candidate))
                .unwrap_or(false);

            if found {
                return Some(index);
            }
        }
    }

    None
}

/// Inflate one member into memory, capped by `decode_budget_bytes()`.
/// CONTRACT: declared `entry.size() > budget` -> `None` without inflating; actual
/// inflated bytes are read via `take(budget + 1)` and re-checked `<= budget` (a zip
/// header can understate the true size), so an oversized or dishonest member yields `None`
/// after at most `budget + 1` bytes.
fn member_bytes(archive: &mut ZipArchive<File>, index: usize) -> Option<Vec<u8>> {
    let entry = archive.by_index(index).ok()?;
    let budget = decode_budget_bytes();

    if entry.size() > budget {
        return None;
    }

    let mut bytes = Vec::new();
    entry.take(budget + 1).read_to_end(&mut bytes).ok()?;

    (bytes.len() as u64 <= budget).then_some(bytes)
}

/// Build the `DimensionKey` for `path`: path + `std::fs::metadata` version (`modified`,
/// `len`); metadata failure gives `modified=None`, `len=0`.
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

/// Store a probed size (including `None`) under `key`; ignores a poisoned mutex.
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

    /// Write a stored (uncompressed) zip at `path` with `members` in the given order;
    /// stored, not deflated, so fixtures exercise member selection only.
    fn write_container(path: &Path, members: &[(&str, Vec<u8>)]) {
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        let mut writer = zip::ZipWriter::new(File::create(path).expect("a zip to write"));

        for (name, bytes) in members {
            writer.start_file(*name, options).expect("a member");
            writer.write_all(bytes).expect("bytes");
        }

        writer.finish().expect("a finished zip");
    }

    fn bmp(width: u32, height: u32) -> Vec<u8> {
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

    /// `PREVIEW_MEMBERS` order overrides zip entry order: `mergedimage.png` wins even when
    /// another preview member is written first.
    #[test]
    fn reads_the_document_rather_than_the_thumbnail() {
        let path = std::env::temp_dir().join("rust-hover-preview-container-order");

        for (picture, other) in [
            ("mergedimage.png", "Thumbnails/thumbnail.png"),
            ("mergedimage.png", "QuickLook/Thumbnail.png"),
            ("mergedimage.png", "previews/preview.png"),
        ] {
            write_container(&path, &[(other, bmp(3, 5)), (picture, bmp(6, 7))]);

            assert_eq!(
                dimensions(&path),
                Some((6, 7)),
                "`{picture}` is the picture read, though `{other}` is written first"
            );
        }

        std::fs::remove_file(&path).ok();
    }

    /// A container holding only `QuickLook/Thumbnail.png` still reports its size (a
    /// thumbnail beats no preview at all).
    #[test]
    fn reads_the_thumbnail_when_it_is_all_the_container_holds() {
        let path = std::env::temp_dir().join("rust-hover-preview-container-thumbnail");
        write_container(&path, &[("QuickLook/Thumbnail.png", bmp(4, 6))]);

        assert_eq!(dimensions(&path), Some((4, 6)));

        std::fs::remove_file(&path).ok();
    }

    #[test]
    fn clearing_the_dimensions_gives_the_held_containers_back() {
        let key = dimension_key(Path::new("cleared.psd"));
        DIMENSIONS
            .lock()
            .expect("project dimensions")
            .insert(key.clone(), Some((75, 50)));
        assert!(DIMENSIONS
            .lock()
            .expect("project dimensions")
            .get(&key)
            .is_some());

        clear_dimensions();

        assert!(
            DIMENSIONS
                .lock()
                .expect("project dimensions")
                .get(&key)
                .is_none(),
            "the away flush gives the measured container sizes back"
        );
    }
}
