//! Audio classification helpers: the `[audio]` name list row plus the in-memory "probed audio
//! only" verdict for containers that hold a playable sound and no video stream.
//!
//! The name list is `lists::AUDIO` (`Entries::Bare`, section `audio`, key `extensions`) in
//! `src/formats/lists/list_store.rs`, over `DEFAULT_AUDIO_EXTENSIONS` in
//! `src/formats/lists/built_ins.rs`. Containers another kind claims by name (e.g. `.mp4`,
//! `.mka`, `.ogg`) become `PreviewType::Audio` only after `remember_audio_only` records the
//! probe verdict: `src/formats/routing.rs::claim_video` declines a probed file and `claim_audio`
//! accepts it.

use crate::cache::BoundedCache;
use crate::formats::head;
use once_cell::sync::Lazy;
use std::path::Path;
use std::sync::Mutex;

/// Probe verdicts (`head::Key -> ()`) for containers found to hold a playable sound and no
/// video stream.
///
/// The lists cannot settle this: `.mp4`, `.mka` and `.ogg` hold either film or song depending
/// on their streams. `src/ui/preview_window/video_probe.rs` calls `remember_audio_only` when
/// its probe finds no picture and `src/readers/audio_track.rs::ask` finds a playable sound;
/// routing then answers the file as `PreviewType::Audio`, which lays the replayed hover out
/// as the audio card instead of a video with nothing to draw.
/// Keyed by file + version (`src/formats/head.rs::Key`: path + mtime + len), the same key
/// `content_type` answers use, so a replaced file is probed again.
/// INVARIANT: in-memory only; cleared by `clear_audio_only` (away flush) and LRU-evicted at
/// `AUDIO_ONLY_MAX_ENTRIES`.
static AUDIO_ONLY: Lazy<Mutex<BoundedCache<head::Key, ()>>> =
    Lazy::new(|| Mutex::new(BoundedCache::new(AUDIO_ONLY_MAX_ENTRIES)));

/// Capacity of `AUDIO_ONLY` (`BoundedCache` LRU); bounds verdicts remembered across a
/// session's folder sweeps.
const AUDIO_ONLY_MAX_ENTRIES: usize = 512;

/// Record that a probe found a playable sound and no picture in `path`, keyed by
/// `head::key(path)`.
pub fn remember_audio_only(path: &Path) {
    let key = head::key(path);

    if let Ok(mut remembered) = AUDIO_ONLY.lock() {
        remembered.insert(key, ());
    }
}

/// Whether `path`'s current version is recorded as audio-only; builds `head::key(path)` (one
/// `fs::metadata`).
pub fn probed_audio_only(path: &Path) -> bool {
    let key = head::key(path);

    AUDIO_ONLY
        .lock()
        .is_ok_and(|remembered| remembered.contains_key(&key))
}

/// Whether the file version keyed by `key` is recorded as audio-only; no disk access.
///
/// Callers holding a `head::Key` already (`src/formats/routing.rs::{claim_video, claim_audio}`,
/// `src/formats/content_type/probe.rs::answered`) avoid the `fs::metadata` that
/// `probed_audio_only` pays per question.
/// CONTRACT: missing files have a key like any other (`head::key`: mtime None, len 0) and can
/// never be in the map because nothing remembers an unprobed file.
pub fn probed_audio_only_in(key: &head::Key) -> bool {
    AUDIO_ONLY
        .lock()
        .is_ok_and(|remembered| remembered.contains_key(key))
}

/// Drop all audio-only verdicts; called by the away flush (`src/app/away_flush.rs`).
pub(crate) fn clear_audio_only() {
    if let Ok(mut remembered) = AUDIO_ONLY.lock() {
        remembered.clear();
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    #[test]
    fn remembers_audio_only_by_file_version() {
        let dir = std::env::temp_dir().join("rhp-audio-formats-tests");
        let _ = std::fs::create_dir_all(&dir);
        let path = dir.join("container.mp4");
        std::fs::write(&path, b"v1").expect("write v1");

        assert!(!probed_audio_only(&path));
        remember_audio_only(&path);
        assert!(probed_audio_only(&path));
        assert!(probed_audio_only_in(&head::key(&path)));

        // Longer rewrite changes head::Key (path + mtime + len), so the verdict misses.
        let mut f = std::fs::File::create(&path).expect("rewrite v2");
        f.write_all(b"version-two-longer").expect("write v2");
        drop(f);
        assert!(!probed_audio_only(&path));

        let _ = std::fs::remove_file(path);
    }
}
