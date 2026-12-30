//! Disk level of the audio track memo: probed [`Track`] answers persisted so a later run opens a
//! folder with rows filled and no probe (XREF: `src/readers/audio_track.rs::ask`).
//!
//! One file per answer at `<general_folder>/audio-track-<16 hex>` (`folder()`, `entry_path`),
//! sharing the `general_disk_cache_mb` budget and folder with film subtitle extractions
//! (`src/ui/preview_window/subtitle_files.rs::trim_folder`). A file per answer, not a shared
//! index: eviction picks the oldest modified time (`trim_folder` sorts by mtime), one evicted
//! entry is one `remove_file`, and no read-modify-write of an index written from several
//! threads (hover measure thread, film load worker, playlist prober).
//!
//! CONTRACT: only a [`Track`] is ever stored — a probe that found nothing writes nothing here
//! (`src/readers/audio_track.rs::remember` only accepts a `Track`), because a cached emptiness
//! would outlive the run that found it (a player installed later, a format learned later) and
//! never be revisited.

use super::{Player, Track};
use crate::formats::head;
use std::hash::{Hash, Hasher};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::{SystemTime, UNIX_EPOCH};

/// Entry format version (first byte of every entry; see `encode`).
/// CONTRACT: any mismatch -> `decode` returns `None` and `entry` deletes the file (a miss costs
/// one probe; a misread stamp/field would show wrong facts on a card).
const VERSION: u8 = 1;

/// Entry file-name prefix in the shared `general` folder: `<PREFIX><16 hex>` (subtitles live in
/// per-film subfolders there). GOTCHA: must contain no `.` — `write_whole` uses
/// `with_extension("writing")`, which replaces everything after the last dot.
const PREFIX: &str = "audio-track-";

/// Trim cadence in writes. `WRITES.fetch_add(1) % TRIM_EVERY_WRITES == 0` fires on the 1st write
/// (old value 0) and then every 64th (writes 65, 129, ...) —
/// `src/ui/preview_window/subtitle_files.rs::trim_now` walks the whole shared folder, so trimming
/// after every write would re-read the folder per song.
/// shortcut: an entry can push the folder over budget until the next cadence tick or the tray's
/// own trim (`src/shell/tray/commands/setters.rs` calls `trim_subtitle_cache`); upgrade to a
/// running byte count if the budget is ever raised far enough to matter.
const TRIM_EVERY_WRITES: u64 = 64;

/// Count of successful `store` writes (Relaxed); drives the `TRIM_EVERY_WRITES` cadence.
static WRITES: AtomicU64 = AtomicU64::new(0);

/// Shared `general` folder holding these entries beside film subtitle subfolders.
/// XREF: `src/ui/preview_window/subtitle_files.rs::general_folder` (re-exported as
/// `crate::ui::preview_window::general_folder`): `<temp>/rust-hover-preview/general` in
/// production (via `src/engines/document_cache.rs::temp_folder`),
/// `<temp>/rust-hover-preview-subtitle-tests` under `cfg(test)`.
fn folder() -> PathBuf {
    crate::ui::preview_window::general_folder()
}

/// Entry path for one file version: `<general_folder>/audio-track-<16 hex>`.
///
/// Hash recipe (`crate::cache::StableHasher`, fixed-key SipHash-2-4): lowercased lossy path,
/// then `nanos(modified)` (`Option<u64>`), then `len`. Ingredients shared with
/// `src/ui/preview_window/subtitle_files.rs::key` (path, len, mtime) and
/// `src/engines/document_cache.rs::key` (adds engine), but field order differs — GOTCHA:
/// changing fields/order invalidates every existing entry. `audio-track-` prefix + no extension
/// keeps the name disjoint from subtitle subfolders.
fn entry_path(key: &head::Key) -> PathBuf {
    let (path, modified, len) = key.stamp();
    let mut hasher = crate::cache::StableHasher::new();

    path.to_string_lossy().to_lowercase().hash(&mut hasher);
    // None = metadata/mtime unavailable; hashed as Option so it cannot collide with Some(ns).
    // `store` refuses to write an entry for such a path (no stamp to keep it under).
    nanos(modified).hash(&mut hasher);
    len.hash(&mut hasher);

    folder().join(format!("{PREFIX}{:016x}", hasher.finish()))
}

/// UNIT: nanoseconds since `UNIX_EPOCH` (hashed into `entry_path` and stored in the entry);
/// `None` if unavailable/pre-epoch, saturates at `u64::MAX`.
fn nanos(modified: Option<SystemTime>) -> Option<u64> {
    modified
        .and_then(|modified| modified.duration_since(UNIX_EPOCH).ok())
        .map(|since| u64::try_from(since.as_nanos()).unwrap_or(u64::MAX))
}

/// `Track` stored for the current version of `path`, if an entry exists and decodes cleanly.
///
/// CONTRACT: any mismatch (other `VERSION`, non-matching stamp name/len/mtime, truncated or
/// empty entry) is a miss AND the entry file is deleted on sight — derived data, re-probed
/// once, never kept to be re-read for the rest of the machine's life. Missing/unreadable entry
/// file is a plain `None` (nothing to delete). No panics.
pub(super) fn entry(path: &Path) -> Option<Track> {
    let key = head::key(path);
    let file = entry_path(&key);
    let track = decode(&std::fs::read(&file).ok()?, &key);

    if track.is_none() {
        let _ = std::fs::remove_file(&file);
    }

    track
}

/// Persist `track` for the current version of `path` via `write_whole`, then run the
/// `TRIM_EVERY_WRITES` cadence trim.
///
/// CONTRACT: silent on failure (unwritable folder, failed rename -> next run re-probes; never
/// fails a preview); a file with no mtime stamp (`head::key` metadata failed) is not stored.
/// ORDER: `create_dir_all` -> `write_whole` -> (on the cadence) `trim_subtitle_cache`.
pub(super) fn store(path: &Path, track: &Track) {
    let key = head::key(path);

    if nanos(key.stamp().1).is_none() {
        return;
    }

    let file = entry_path(&key);

    if std::fs::create_dir_all(folder()).is_err() {
        return;
    }

    if write_whole(&file, &encode(&key, track)).is_none() {
        return;
    }

    // Shared-folder trim: film subfolders beside these entries count against the same budget
    // and the oldest unit of either kind goes first
    // (`src/ui/preview_window/subtitle_files.rs::trim_folder`).
    if WRITES
        .fetch_add(1, Ordering::Relaxed)
        .is_multiple_of(TRIM_EVERY_WRITES)
    {
        crate::ui::preview_window::trim_subtitle_cache();
    }
}

/// Write `bytes` to `<path>.writing`, then `std::fs::rename` over `path` (replaces an existing
/// file on Windows). A crash mid-write leaves only a `.writing` file, never read because readers
/// open only exact `<hash>` paths; `trim_folder` counts/removes it like any other file.
/// GOTCHA: `with_extension("writing")` replaces text after the last `.` in the file name — entry
/// names must have no dot (see `PREFIX`).
/// XREF: same discipline as `src/engines/document_cache.rs::write_whole`.
fn write_whole(path: &Path, bytes: &[u8]) -> Option<()> {
    let writing = path.with_extension("writing");
    std::fs::write(&writing, bytes).ok()?;
    std::fs::rename(&writing, path).ok()?;

    Some(())
}

/// Encode one entry (all integers little-endian):
/// `VERSION` u8, player u8 (0 = Native, 1 = Ffmpeg), len u64, mtime present u8 + nanos u64,
/// lowercased lossy path (u32 byte len + UTF-8), codec (u16 byte len + UTF-8; empty = `None`),
/// then rate u32 / channels u16 / bitrate u32 / duration f64 bits, each as u8 present + value.
/// GOTCHA: any layout change must bump `VERSION` (old entries become misses).
fn encode(key: &head::Key, track: &Track) -> Vec<u8> {
    let (path, modified, len) = key.stamp();
    let mut bytes = vec![
        VERSION,
        match track.player {
            Player::Native => 0,
            Player::Ffmpeg => 1,
        },
    ];

    bytes.extend_from_slice(&len.to_le_bytes());
    bytes.push(u8::from(nanos(modified).is_some()));
    bytes.extend_from_slice(&nanos(modified).unwrap_or(0).to_le_bytes());

    let name = path.to_string_lossy().to_lowercase();
    bytes.extend_from_slice(&(name.len() as u32).to_le_bytes());
    bytes.extend_from_slice(name.as_bytes());

    let codec = track.codec.as_deref().unwrap_or_default();
    bytes.extend_from_slice(&(codec.len() as u16).to_le_bytes());
    bytes.extend_from_slice(codec.as_bytes());
    bytes.push(u8::from(track.rate.is_some()));
    bytes.extend_from_slice(&track.rate.unwrap_or(0).to_le_bytes());
    bytes.push(u8::from(track.channels.is_some()));
    bytes.extend_from_slice(&track.channels.unwrap_or(0).to_le_bytes());
    bytes.push(u8::from(track.bitrate.is_some()));
    bytes.extend_from_slice(&track.bitrate.unwrap_or(0).to_le_bytes());
    bytes.push(u8::from(track.duration.is_some()));
    bytes.extend_from_slice(&track.duration.unwrap_or(0.0).to_le_bytes());

    bytes
}

/// Decode an entry and accept it only for this version of this file: the stored stamp
/// (lowercased name, len, mtime nanos) is compared against `key`, never trusted — a copied,
/// half-replaced or hash-colliding entry is a miss. Layout: see `encode`; any short read or
/// invalid presence tag returns `None`.
fn decode(bytes: &[u8], key: &head::Key) -> Option<Track> {
    let mut entry = Reading { bytes, at: 0 };

    if entry.byte()? != VERSION {
        return None;
    }

    let player = match entry.byte()? {
        0 => Player::Native,
        1 => Player::Ffmpeg,
        _ => return None,
    };

    let len = entry.number(8)?;
    let modified = match entry.byte()? {
        0 => None,
        1 => Some(entry.number(8)?),
        _ => return None,
    };
    let name_len = entry.number(4)? as usize;
    let name = String::from_utf8(entry.take(name_len)?.to_vec()).ok()?;

    let codec_len = entry.number(2)? as usize;
    let codec = String::from_utf8(entry.take(codec_len)?.to_vec()).ok()?;
    let rate = entry
        .optional(|entry| entry.number(4))?
        .map(|rate| rate as u32);
    let channels = entry
        .optional(|entry| entry.number(2))?
        .map(|channels| channels as u16);
    let bitrate = entry
        .optional(|entry| entry.number(4))?
        .map(|bitrate| bitrate as u32);
    let duration = entry.optional(|entry| entry.number(8))?.map(f64::from_bits);

    let (path, written, written_len) = key.stamp();

    if name != path.to_string_lossy().to_lowercase()
        || len != written_len
        || modified != nanos(written)
    {
        return None;
    }

    Some(Track {
        player,
        codec: (!codec.is_empty()).then_some(codec),
        rate,
        channels,
        bitrate,
        duration,
    })
}

/// Cursor over one entry's bytes. Every read returns `None` when it would run past the end, so a
/// truncated entry yields `None` from `decode` without panicking (`take` uses `checked_add`).
struct Reading<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl Reading<'_> {
    /// Advance by `count` bytes; `None` if `count` overflows or runs past the end.
    fn take(&mut self, count: usize) -> Option<&[u8]> {
        let end = self.at.checked_add(count)?;
        let taken = self.bytes.get(self.at..end)?;
        self.at = end;

        Some(taken)
    }

    fn byte(&mut self) -> Option<u8> {
        Some(self.take(1)?[0])
    }

    /// Read `width` bytes little-endian into a `u64` (`None` if out of range).
    fn number(&mut self, width: usize) -> Option<u64> {
        Some(
            self.take(width)?
                .iter()
                .enumerate()
                .fold(0u64, |value, (shift, byte)| {
                    value | (u64::from(*byte) << (shift * 8))
                }),
        )
    }

    /// Optional field: prefix 0 -> `Some(None)`; prefix 1 -> read value as `Some(Some(v))`;
    /// any other prefix -> `None` (invalid entry).
    fn optional(&mut self, read: impl FnOnce(&mut Self) -> Option<u64>) -> Option<Option<u64>> {
        match self.byte()? {
            0 => Some(None),
            1 => read(self).map(Some),
            _ => None,
        }
    }
}

#[cfg(test)]
mod tests;
