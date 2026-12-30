//! Decoded frames of a picture that plays that this pin already holds, so a drag on the bar's
//! track can be shown the frame under it without re-walking the file.
//!
//! WHY hold them: GIF/APNG/WebP frames are delta-coded with no frame index, so reaching frame `n`
//! decodes every frame before it (see `src/ui/preview_window/pin_index.rs` module doc;
//! `src/formats/animation_frames.rs::timeline` walks only delays, no pixels). Frames landed by a
//! pin install, take-up or relayout are remembered here; a hand returning to one is served at once
//! (`src/ui/preview_window/pin_playback.rs::show_the_frame_of_the_file`).
//!
//! It is a fixed byte budget, not a whole file: frames are held decoded and scaled to the pin's
//! box, oldest evicted first, so recent frames survive a long drag. Distinct from
//! `src/ui/preview_window/image_cache.rs` (one still frame per file/version/size) and from
//! `src/ui/preview_window/pin_index.rs` (background whole-run index, config-budgeted).

use super::*;

/// Byte budget for the held run: 64 MiB, fixed here (unlike `pin_index`'s config-driven budget).
/// UNIT: bytes = sum of held `ImageFrame::pixels.len()` (BGRA, 4 bytes per pixel); `remember`
/// evicts oldest frames until the total is at or below this.
pub(super) const SCRUB_RETAINED_BYTES: usize = 64 * 1024 * 1024;

/// What a held run is valid for: path, file version and scaled pixel size (same key as
/// `ImageCacheKey`, minus metadata; `src/ui/preview_window/image_cache.rs`).
/// GOTCHA: `remember` validates the key and resets the run on mismatch; `at`/`nearest` check only `path`.
struct ScrubKey {
    path: PathBuf,
    version: FileVersion,
    width: u32,
    height: u32,
}

struct Scrub {
    key: ScrubKey,
    /// Frames in hand, keyed by `ImageFrame::file_index` (0-based from the file's first frame).
    held: HashMap<usize, Arc<ImageFrame>>,
    /// Insertion order (FIFO): the oldest `file_index` entries are evicted first.
    order: VecDeque<usize>,
    /// UNIT: bytes, sum of held `ImageFrame::pixels.len()`; kept `<= SCRUB_RETAINED_BYTES`.
    bytes: usize,
}

static SCRUB: Lazy<Mutex<Option<Scrub>>> = Lazy::new(|| Mutex::new(None));

/// Hold the frames a decode just answered with, so a hand returning to them is served at once.
///
/// Called where a decode answer is installed (pin install, take-up, relayout), not where asked.
/// Key from the first frame's `width`/`height` + `file_version(path)`; empty/zero-size is a no-op;
/// a different key resets the run; duplicate `file_index` skipped; oldest evicted over budget.
pub(super) fn remember(path: &Path, frames: &[Arc<ImageFrame>]) {
    let Some(first) = frames.first() else {
        return;
    };
    let (width, height) = (first.width, first.height);
    if width == 0 || height == 0 {
        return;
    }
    let key = ScrubKey {
        path: path.to_path_buf(),
        version: file_version(path),
        width,
        height,
    };

    let Ok(mut scrub) = SCRUB.lock() else {
        return;
    };
    let scrub = scrub.get_or_insert_with(|| Scrub {
        key: ScrubKey {
            path: key.path.clone(),
            version: key.version.clone(),
            width: key.width,
            height: key.height,
        },
        held: HashMap::new(),
        order: VecDeque::new(),
        bytes: 0,
    });

    // Another file, version or pixel size: drop the whole run — frames of two sizes do not line
    // up.
    if scrub.key.path != key.path
        || scrub.key.version != key.version
        || scrub.key.width != key.width
        || scrub.key.height != key.height
    {
        *scrub = Scrub {
            key,
            held: HashMap::new(),
            order: VecDeque::new(),
            bytes: 0,
        };
    }

    for frame in frames {
        if scrub.held.contains_key(&frame.file_index) {
            continue;
        }
        scrub.bytes += frame.pixels.len();
        scrub.held.insert(frame.file_index, Arc::clone(frame));
        scrub.order.push_back(frame.file_index);
    }

    while scrub.bytes > SCRUB_RETAINED_BYTES {
        let Some(oldest) = scrub.order.pop_front() else {
            break;
        };
        if let Some(frame) = scrub.held.remove(&oldest) {
            scrub.bytes = scrub.bytes.saturating_sub(frame.pixels.len());
        }
    }
}

/// Frame of `path` with `ImageFrame::file_index == index`, if held.
/// CONTRACT: compares `path` only (`remember` validated the run's key); `None` on miss or a
/// poisoned lock.
pub(super) fn at(path: &Path, index: usize) -> Option<Arc<ImageFrame>> {
    let scrub = SCRUB.lock().ok()?;
    let scrub = scrub.as_ref()?;
    if scrub.key.path != path {
        return None;
    }

    scrub.held.get(&index).map(Arc::clone)
}

/// Held frame of `path` nearest `index` (`file_index`), shown while the named frame decodes.
/// CONTRACT: tie breaks to the smaller `file_index` (`min_by_key((distance, held))`); `path`-only
/// check, as `at`.
pub(super) fn nearest(path: &Path, index: usize) -> Option<(usize, Arc<ImageFrame>)> {
    let scrub = SCRUB.lock().ok()?;
    let scrub = scrub.as_ref()?;
    if scrub.key.path != path {
        return None;
    }

    scrub
        .held
        .iter()
        .map(|(held, frame)| (held.abs_diff(index), *held, frame))
        .min_by_key(|(distance, held, _)| (*distance, *held))
        .map(|(_, held, frame)| (held, Arc::clone(frame)))
}

/// Drop the held run (pin close/swaps, away flush; `src/ui/preview_window/pin_lifecycle.rs`,
/// `src/ui/preview_window/pin_swap.rs`, `src/ui/preview_window.rs::flush_the_memory_caches`).
pub(super) fn forget() {
    if let Ok(mut scrub) = SCRUB.lock() {
        *scrub = None;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn a_frame(file_index: usize, side: u32) -> Arc<ImageFrame> {
        let mut frame = ImageFrame::new(vec![0u8; (side * side * 4) as usize], side, side, 100);
        frame.file_index = file_index;
        Arc::new(frame)
    }

    fn a_file() -> PathBuf {
        let path = std::env::temp_dir().join("pin-scrub-tests").join("run.gif");
        std::fs::create_dir_all(path.parent().expect("a folder")).expect("a fixture folder");
        std::fs::write(&path, b"GIF89a").expect("a fixture file");
        path
    }

    /// A decoded run is served again: `at` finds held frames, `nearest` offers the closest held
    /// frame (`12` toward `40`), and another file is another run (`path`-only check).
    #[test]
    fn a_decoded_run_is_shown_again_and_the_nearest_one_is_offered_while_the_rest_decodes() {
        forget();
        let path = a_file();
        let frames: Vec<Arc<ImageFrame>> = [10, 11, 12]
            .into_iter()
            .map(|index| a_frame(index, 4))
            .collect();
        remember(&path, &frames);

        assert_eq!(
            at(&path, 11).map(|frame| frame.file_index),
            Some(11),
            "a frame that has been decoded is a frame that can be shown"
        );
        assert!(at(&path, 99).is_none(), "and one that has not, is not");

        let (index, frame) = nearest(&path, 40).expect("the nearest frame that is held");
        assert_eq!(
            (index, frame.file_index),
            (12, 12),
            "the nearest of the run"
        );

        // And it is the run of a file and a size: another file, or another size, is another run.
        let elsewhere = path.with_file_name("other.gif");
        std::fs::write(&elsewhere, b"GIF89a").expect("a fixture file");
        assert!(at(&elsewhere, 11).is_none(), "a run is held for one file");

        forget();
        assert!(at(&path, 11).is_none(), "and given back whole");
    }

    /// Over budget, eviction starts at the oldest inserted frame: frame `0` is gone while the
    /// newest (`how_many - 1`) is kept.
    #[test]
    fn a_run_longer_than_its_budget_gives_the_oldest_frames_back() {
        forget();
        let path = a_file();
        let side = 256;
        let bytes = (side * side * 4) as usize;
        let how_many = SCRUB_RETAINED_BYTES / bytes + 4;

        let frames: Vec<Arc<ImageFrame>> =
            (0..how_many).map(|index| a_frame(index, side)).collect();
        remember(&path, &frames);

        assert!(
            at(&path, 0).is_none(),
            "the oldest frames are the ones given back"
        );
        assert!(
            at(&path, how_many - 1).is_some(),
            "and the newest are the ones kept"
        );
        forget();
    }
}
