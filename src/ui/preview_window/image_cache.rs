//! Decoded pictures kept by the version of the file they came from, so a second hover of the
//! same file at the same size costs a lookup rather than a decode.

use super::*;

/// A frame's place in the cache and what it is accounted as. The cache's own order is the
/// least-recently-used order (`crate::cache::BoundedCache`), so an entry carries no stamp of its
/// own: a counter rather than a clock was enough, and the table's own links make the eviction O(1).
pub(super) struct ImageCacheEntry {
    /// Held behind an `Arc` because a frame is the size of the box it is decoded into —
    /// 33 MB at 4K — and both the store and every hit used to copy all of it: a cache that
    /// exists to avoid decoding a file was paying a memcpy per answer instead. One allocation
    /// is made where the pixels are, and the cache and the player share it.
    pub(super) frame: Arc<ImageFrame>,
    /// The pixels plus the key's path, the key and entry structures and the table's own share.
    pub(super) bytes: usize,
}

/// The file's modification time and length: what says a file is not the one that
/// was decoded last time.
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct FileVersion {
    pub(super) modified: Option<SystemTime>,
    pub(super) len: u64,
}

/// What a held frame is only valid for.
///
/// The file and its version are the obvious part. The pixel size is there as
/// well because a frame is stored decoded *and scaled*: the same photo shown at
/// 100% and at fit-to-screen really is different pixels, so only the size that
/// was asked for can be handed back for it. And the metadata key is there
/// because two settings of `Apply Metadata` can make the same file at the same
/// size two different pictures: orientation and an ICC conversion are applied
/// after the decode, so a frame made with EXIF off is not the frame made with it
/// on (see `formats::metadata`).
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct ImageCacheKey {
    pub(super) path: PathBuf,
    pub(super) version: FileVersion,
    pub(super) width: u32,
    pub(super) height: u32,
    pub(super) metadata: u8,
}

/// The most frames the cache may hold, whatever the byte budget allows: the ceiling documented
/// beside `image_cache_mb` (see `ARCHITECTURE.md`). A sweep of many tiny pictures must not grow
/// the table without end when each frame is a handful of bytes.
pub(super) const IMAGE_CACHE_MAX_ENTRIES: usize = 2048;

/// Bytes one `HashMap` slot and its control overhead take beyond the key and value themselves.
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

/// The memory the cache may hold, read from the configuration each time rather
/// than captured, so an edit to `image_cache_mb` applies without a restart.
pub(super) fn image_cache_limit_bytes() -> usize {
    let megabytes = CONFIG
        .lock()
        .map(|config| sanitize_image_cache_mb(config.image_cache_mb))
        .unwrap_or(DEFAULT_IMAGE_CACHE_MB);

    megabytes as usize * 1024 * 1024
}

/// What an entry is accounted as: the decoded pixels, the path's own bytes, the key and entry
/// structures, and the table slot they sit in — so a cache of many tiny pictures is counted for
/// the keys and buckets it holds and not only for the few pixels it decoded.
pub(super) fn image_cache_entry_bytes(key: &ImageCacheKey, frame: &ImageFrame) -> usize {
    frame.pixels.len()
        + key.path.as_os_str().len()
        + std::mem::size_of::<ImageCacheKey>()
        + std::mem::size_of::<ImageCacheEntry>()
        + IMAGE_CACHE_BUCKET_OVERHEAD
}

/// Drop frames, least recently used first, until the cache fits inside `limit`.
///
/// A limit of zero empties it, which is what makes `image_cache_mb = 0` mean
/// "hold nothing" rather than "hold everything until something else is stored".
///
/// The one thing it is for is memory: the budget is read from the configuration on every call,
/// so a figure typed into the tray applies at the next decode rather than at a restart, and a
/// figure typed down frees what is already held at the moment it is set (`trim_image_cache`)
/// rather than at the next decode that happens to pass through. Which frames go is a policy —
/// *least recently used*, not *largest*, and not *first decoded* — because a cache of decoded
/// frames that evicts by size keeps re-decoding a file the user has moved on from and evicts
/// nothing at all when every frame is the same size. The order is the table's own, so popping
/// the oldest frame is O(1) rather than a scan and a key clone per drop.
pub(super) fn image_cache_trim(cache: &mut ImageCache, limit: usize) {
    while cache.bytes > limit {
        let Some((_, dropped)) = cache.entries.pop_lru() else {
            break;
        };

        cache.bytes = cache.bytes.saturating_sub(dropped.bytes);
    }
}

/// Trim the image cache to the configured size now, which is what the tray asks for
/// when a smaller size is chosen: what is over the new budget is freed at the moment
/// it is set rather than at the next decode that happens to pass through here.
pub(crate) fn trim_image_cache() {
    let limit = image_cache_limit_bytes();
    if let Ok(mut cache) = IMAGE_CACHE.lock() {
        image_cache_trim(&mut cache, limit);
    }
}

/// Give back every decoded frame the run is holding, which is what the away timer asks for once
/// nobody is at the keyboard to hover a picture (see `app::away_flush`).
///
/// The whole of the pool is emptied rather than trimmed to a smaller figure: what a flush is for is
/// a machine left alone, and a cache holding "as much as the budget allows" of pictures nobody is
/// looking at is the thing being given back rather than a smaller version of it. Nothing on screen
/// is taken by it — a window is drawn from the frames it holds through the media, and the cache's
/// reference is one of several rather than the last.
pub(crate) fn clear_image_cache() {
    if let Ok(mut cache) = IMAGE_CACHE.lock() {
        image_cache_clear(&mut cache);
    }
}

/// Empty the pool and give its tables back. `BoundedCache::clear` shrinks the index, the entry
/// table and the free list before returning, so the capacity a full pool took is not kept.
pub(super) fn image_cache_clear(cache: &mut ImageCache) {
    cache.entries.clear();
    cache.bytes = 0;
}

/// The frame held for `key`, if the cache still has it.
pub(super) fn image_cache_get(key: &ImageCacheKey) -> Option<Arc<ImageFrame>> {
    let limit = image_cache_limit_bytes();
    let mut cache = IMAGE_CACHE.lock().ok()?;

    image_cache_get_from(&mut cache, key, limit)
}

/// The same lookup against a cache the caller holds, for a trim or a test that owns its own.
pub(super) fn image_cache_get_from(
    cache: &mut ImageCache,
    key: &ImageCacheKey,
    limit: usize,
) -> Option<Arc<ImageFrame>> {
    image_cache_trim(cache, limit);
    cache.entries.get(key).map(|entry| &entry.frame).cloned()
}

/// Hold `frame` for `key`, dropping whatever no longer fits beside it.
pub(super) fn image_cache_put(key: ImageCacheKey, frame: Arc<ImageFrame>) {
    let limit = image_cache_limit_bytes();
    let Ok(mut cache) = IMAGE_CACHE.lock() else {
        return;
    };

    image_cache_put_into(&mut cache, key, frame, limit);
}

/// The same store against a cache the caller holds, keeping both the byte budget and the entry
/// ceiling: a key not in the pool at the ceiling drops the least recently used frame first so the
/// table's own eviction never drops one whose bytes were not subtracted here.
pub(super) fn image_cache_put_into(
    cache: &mut ImageCache,
    key: ImageCacheKey,
    frame: Arc<ImageFrame>,
    limit: usize,
) {
    image_cache_trim(cache, limit);

    let bytes = image_cache_entry_bytes(&key, &frame);
    // A frame larger than the whole budget would evict everything else and still
    // not fit, so it is simply not held.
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
