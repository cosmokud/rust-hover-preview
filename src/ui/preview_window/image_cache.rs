//! Decoded picture frames keyed by file version, pixel size and metadata pixel-key, so a repeat
//! hover of the same file at the same box costs a lookup rather than a decode.

use super::*;

/// One cached frame and its accounted byte charge.
///
/// Entry order is the table's own LRU list (`crate::cache::BoundedCache` links), so an entry
/// carries no timestamp or counter; `pop_lru` is O(1) with no scan or key clone.
pub(super) struct ImageCacheEntry {
    /// Shared with the media/player rather than copied: a 4K RGBA frame is ~33 MB.
    /// CONTRACT: cache hits clone the `Arc`, never the pixel buffer.
    pub(super) frame: Arc<ImageFrame>,
    /// Byte charge from `image_cache_entry_bytes` (pixels, path bytes, key/entry structs and
    /// `IMAGE_CACHE_BUCKET_OVERHEAD`).
    pub(super) bytes: usize,
}

/// File identity: modification time (`None` if unreadable) and length; a mismatch invalidates
/// the cached frame. A missing file gives `(None, 0)` (see `file_version`).
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct FileVersion {
    pub(super) modified: Option<SystemTime>,
    pub(super) len: u64,
}

/// Validity key for a cached frame.
///
/// - `width`/`height`: frames are stored decoded *and scaled* to the requested box, so a
///   different size is different pixels.
/// - `metadata`: `u8` bitmask from `crate::formats::metadata::Settings::pixel_key`
///   (`exif | xmp << 1 | icc << 2`); EXIF/XMP orientation and ICC-to-sRGB conversion are applied
///   after decode, so toggling any of those three changes the pixels.
///   XREF: `src/formats/metadata.rs::Settings::pixel_key`.
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct ImageCacheKey {
    pub(super) path: PathBuf,
    pub(super) version: FileVersion,
    pub(super) width: u32,
    pub(super) height: u32,
    pub(super) metadata: u8,
}

/// Entry-count ceiling beside the `image_cache_mb` byte budget (`ARCHITECTURE.md`, frame-cache
/// paragraph): a sweep of many tiny frames must not grow keys/buckets without bound.
pub(super) const IMAGE_CACHE_MAX_ENTRIES: usize = 2048;

/// Flat per-entry allowance for `BoundedCache`'s `HashMap` index slot and control overhead beyond
/// the key/value sizes counted in `image_cache_entry_bytes`.
pub(super) const IMAGE_CACHE_BUCKET_OVERHEAD: usize = 64;

pub(super) struct ImageCache {
    pub(super) entries: crate::cache::BoundedCache<ImageCacheKey, ImageCacheEntry>,
    pub(super) bytes: usize,
}

impl Default for ImageCache {
    fn default() -> Self {
        Self {
            entries: crate::cache::BoundedCache::new(IMAGE_CACHE_MAX_ENTRIES),
            bytes: 0,
        }
    }
}

pub(super) static IMAGE_CACHE: Lazy<Mutex<ImageCache>> =
    Lazy::new(|| Mutex::new(ImageCache::default()));

pub(super) fn file_version(path: &Path) -> FileVersion {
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

/// Live byte budget from `CONFIG.image_cache_mb` (sanitized `0..=MAX_IMAGE_CACHE_MB`; `0` means
/// hold nothing), read per call rather than captured so an edit applies without a restart.
/// UNIT: result = `image_cache_mb` value * 1024 * 1024 bytes; `DEFAULT_IMAGE_CACHE_MB` if the
/// lock fails.
pub(super) fn image_cache_limit_bytes() -> usize {
    let megabytes = CONFIG
        .lock()
        .map(|config| sanitize_image_cache_mb(config.image_cache_mb))
        .unwrap_or(DEFAULT_IMAGE_CACHE_MB);

    megabytes as usize * 1024 * 1024
}

/// Byte charge for one entry: decoded pixels + path bytes + `ImageCacheKey` + `ImageCacheEntry`
/// sizes + `IMAGE_CACHE_BUCKET_OVERHEAD`, so tiny pictures are charged for keys and buckets too.
/// Does not count the `Arc<ImageFrame>` allocation itself.
pub(super) fn image_cache_entry_bytes(key: &ImageCacheKey, frame: &ImageFrame) -> usize {
    frame.pixels.len()
        + key.path.as_os_str().len()
        + std::mem::size_of::<ImageCacheKey>()
        + std::mem::size_of::<ImageCacheEntry>()
        + IMAGE_CACHE_BUCKET_OVERHEAD
}

/// Evict LRU frames (`BoundedCache::pop_lru`) until `cache.bytes <= limit`.
///
/// CONTRACT:
/// - `limit == 0` empties the cache, so `image_cache_mb = 0` means "hold nothing".
/// - Pure over `limit`; callers read the live budget with `image_cache_limit_bytes`
///   (`image_cache_get`/`image_cache_put` on each call, `trim_image_cache` when the tray lowers
///   `image_cache_mb`).
///
/// WHY LRU: drops least-recently-used, not largest or first-decoded; the table's own links make
/// each pop O(1) with no scan or key clone.
pub(super) fn image_cache_trim(cache: &mut ImageCache, limit: usize) {
    while cache.bytes > limit {
        let Some((_, dropped)) = cache.entries.pop_lru() else {
            break;
        };

        cache.bytes = cache.bytes.saturating_sub(dropped.bytes);
    }
}

/// Trim `IMAGE_CACHE` to the live configured budget now. Tray `set_image_cache_mb` publishes
/// `PreviewMessage::TrimCaches` -> `src/ui/preview_window/requests.rs::trim_caches` calls this,
/// so a lowered `image_cache_mb` frees held frames immediately rather than at the next decode.
pub(crate) fn trim_image_cache() {
    let limit = image_cache_limit_bytes();
    if let Ok(mut cache) = IMAGE_CACHE.lock() {
        image_cache_trim(&mut cache, limit);
    }
}

/// Empty `IMAGE_CACHE` now. Nothing on screen is taken: media holds its own `Arc<ImageFrame>`
/// reference, and the cache's is one of several rather than the last.
///
/// Callers: away flush (`src/app/away_flush.rs::flush_the_caches` ->
/// `src/ui/preview_window.rs::flush_the_memory_caches`) and window detach
/// (`src/ui/preview_window/pin_detach.rs::detach_the_pinned_window`).
pub(crate) fn clear_image_cache() {
    if let Ok(mut cache) = IMAGE_CACHE.lock() {
        image_cache_clear(&mut cache);
    }
}

/// Clear entries and reset `bytes`. `BoundedCache::clear` calls `shrink_to_fit` on the index,
/// entry table and free list, so the arena capacity a full pool took is returned (`capacity`
/// stays `IMAGE_CACHE_MAX_ENTRIES`).
pub(super) fn image_cache_clear(cache: &mut ImageCache) {
    cache.entries.clear();
    cache.bytes = 0;
}

/// Frame held for `key` in `IMAGE_CACHE`, after trimming to the live budget; `None` if absent
/// or the lock is poisoned. `BoundedCache::get` promotes the hit to MRU.
pub(super) fn image_cache_get(key: &ImageCacheKey) -> Option<Arc<ImageFrame>> {
    let limit = image_cache_limit_bytes();
    let mut cache = IMAGE_CACHE.lock().ok()?;

    image_cache_get_from(&mut cache, key, limit)
}

/// `image_cache_get` against a caller-owned cache and explicit `limit`; also the production
/// `image_cache_get` road, not only unit tests that own their cache
/// (`src/ui/preview_window/tests/cache.rs`).
pub(super) fn image_cache_get_from(
    cache: &mut ImageCache,
    key: &ImageCacheKey,
    limit: usize,
) -> Option<Arc<ImageFrame>> {
    image_cache_trim(cache, limit);
    cache.entries.get(key).map(|entry| &entry.frame).cloned()
}

/// Store `frame` under `key` in `IMAGE_CACHE` with the live budget, dropping whatever no longer
/// fits. No-op if the lock is poisoned or the entry exceeds the whole budget.
pub(super) fn image_cache_put(key: ImageCacheKey, frame: Arc<ImageFrame>) {
    let limit = image_cache_limit_bytes();
    let Ok(mut cache) = IMAGE_CACHE.lock() else {
        return;
    };

    image_cache_put_into(&mut cache, key, frame, limit);
}

/// Store `frame` under `key` in a caller-owned cache, enforcing both `limit` and
/// `IMAGE_CACHE_MAX_ENTRIES`; trims before and after, and replaces any existing entry's bytes.
///
/// GOTCHA: `BoundedCache::insert` evicts LRU internally at capacity without returning the dropped
/// entry, so a new key at the ceiling is pre-evicted here with `pop_lru` to subtract its bytes.
/// INVARIANT: `cache.bytes` equals the sum of held `ImageCacheEntry::bytes`.
pub(super) fn image_cache_put_into(
    cache: &mut ImageCache,
    key: ImageCacheKey,
    frame: Arc<ImageFrame>,
    limit: usize,
) {
    image_cache_trim(cache, limit);

    let bytes = image_cache_entry_bytes(&key, &frame);
    // Oversize frame: would evict everything else and still exceed `limit`; leave uncached.
    if bytes > limit {
        return;
    }

    if !cache.entries.contains_key(&key) && cache.entries.len() >= IMAGE_CACHE_MAX_ENTRIES {
        if let Some((_, dropped)) = cache.entries.pop_lru() {
            cache.bytes = cache.bytes.saturating_sub(dropped.bytes);
        }
    }

    if let Some(previous) = cache.entries.insert(key, ImageCacheEntry { frame, bytes }) {
        cache.bytes = cache.bytes.saturating_sub(previous.bytes);
    }
    cache.bytes += bytes;

    image_cache_trim(cache, limit);
}
