//! Sound seek memory: where a hovered sound starts and where each sound was last left off.
//!
//! `AudioSeek` (tray `Preview Settings → Audio → Seek` for hovers and `… → Audio → Pin Mode →
//! Seek` for pins; `src/shell/tray/menus.rs`) selects one of four answers. `Remember` is the only
//! mode that resumes stored positions; `Start`/`Middle`/`Random` are pure rules in `planned` (a
//! non-Remember run still lazily loads the file on the unconditional hover-end `flush`).
//!
//! Persistence: one line per sound in `<temp>/rust-hover-preview/audio/seek.txt`
//! (`memory_path`), lazily loaded on first memory access (`with_memory`), written on `remember`
//! at most once per `FLUSH_INTERVAL` (first entry writes immediately) and on `flush` when a hover
//! ends (`src/ui/preview_window/video_playback.rs::stop_video_playback`). `clear_memory` drops the
//! in-memory copy on away flush (`src/app/away_flush.rs::flush_the_caches`); the file stays for
//! the next lazy read.
//!
//! Bound: `MEMORY_LIMIT_BYTES` (1 GiB, hard-coded, no config/tray setting); `render` evicts
//! entries with the smallest `Entry.used` first. Positions are caller-supplied: `audio_clock` in
//! `src/ui/preview_window/audio_engine.rs` (native media-engine clock, or wall clock over an
//! FFmpeg player start); nothing here measures or decodes audio.

use crate::config::config::AudioSeek;
use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::hash::{Hash, Hasher};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Mutex;
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

/// Upper bound on the total bytes of entry lines kept in the seek memory file.
/// UNIT: bytes (1 GiB). Hard-coded ceiling, no `config.ini` or tray setting: a line is ~40 B,
/// nothing prunes lines for deleted files, so this bounds the file over a lifetime of hovers.
/// Eviction order is oldest `Entry.used` first (`render`).
const MEMORY_LIMIT_BYTES: u64 = 1024 * 1024 * 1024;

/// Minimum interval between seek-file writes while a sound plays.
/// UNIT: 5 s. `remember` writes on the first entry, then only when this much has elapsed since
/// the last successful write; `flush` writes on hover end regardless, so a crash/kill loses at
/// most this much position.
/// WHY not per repaint: the card repaints every `AUDIO_NAME_REPAINT` (33 ms) while playing
/// (`src/ui/preview_window/audio_engine.rs::AUDIO_NAME_REPAINT`).
const FLUSH_INTERVAL: Duration = Duration::from_secs(5);

/// Seek memory file path: `<temp>/rust-hover-preview/audio/seek.txt` (non-test), or
/// `<temp>/rust-hover-preview-audio-seek-tests/seek.txt` under `#[cfg(test)]`.
///
/// WHY subfolder: `src/engines/document_cache.rs::discard_leftovers` sweeps loose files directly
/// under `temp_folder()` (`<temp>/rust-hover-preview`) at startup and never descends, so this
/// file survives cleanup.
fn memory_path() -> PathBuf {
    #[cfg(test)]
    let root = std::env::temp_dir().join("rust-hover-preview-audio-seek-tests");
    #[cfg(not(test))]
    let root = std::env::temp_dir()
        .join("rust-hover-preview")
        .join("audio");

    root.join("seek.txt")
}

/// Value of one memory line (`key\tposition\tused`); the key is the `key(path)` hash and is not
/// stored here.
///
/// `used` is read only by `render`'s eviction (ascending = evicted first); it is epoch seconds
/// rather than an `Instant` so it survives restarts in the file.
#[derive(Debug, Clone, Copy, PartialEq)]
struct Entry {
    /// UNIT: seconds into the file; finite and `>= 0.0` (enforced by `parse` and `remember`).
    position: f64,
    /// UNIT: seconds since Unix epoch; read only for LRU eviction in `render`.
    used: u64,
}

/// Process copy of the seek file and its bookkeeping.
struct Memory {
    /// Entries keyed by `key(path)` 16-hex hash.
    entries: HashMap<String, Entry>,
    /// True when `entries` changed since the last successful `write`.
    dirty: bool,
    /// False until the first `with_memory` access loads the file (`read`).
    loaded: bool,
    /// `Instant` of the last successful `write`; `None` until the first write.
    written: Option<Instant>,
}

/// Process-wide seek memory; lazily initialised, then holds the in-memory copy of `seek.txt`.
static MEMORY: Lazy<Mutex<Memory>> = Lazy::new(|| {
    Mutex::new(Memory {
        entries: HashMap::new(),
        dirty: false,
        loaded: false,
        written: None,
    })
});

/// Start position in seconds for `path` under `seek`, given the probed `duration` in seconds.
///
/// Only `Remember` consults the memory (`remembered`); `Start`/`Middle`/`Random` ignore it.
/// CONTRACT: unknown, non-finite or non-positive `duration` -> `Middle`/`Random` fall back to
/// 0.0. `Remember` returns the sanitized remembered position (unclamped when length is unknown)
/// or 0.0 when none; a remembered position past a known length is clamped to `length * 0.99`.
pub fn start_position(path: &Path, seek: AudioSeek, duration: Option<f64>) -> f64 {
    let remembered = match seek {
        AudioSeek::Remember => remembered(path),
        _ => None,
    };

    planned(seek, remembered, duration, anywhere())
}

/// Pure rule behind [`start_position`]: map `seek` to a position using the sanitized `duration`
/// (finite and > 0, else treated as unknown), `remembered`, and `pick` in `0.0..1.0` from
/// `anywhere()`.
///
/// Split out so tests can exercise every mode without a file, clock or random source.
fn planned(seek: AudioSeek, remembered: Option<f64>, duration: Option<f64>, pick: f64) -> f64 {
    let length = duration.filter(|seconds| seconds.is_finite() && *seconds > 0.0);

    match seek {
        AudioSeek::Remember => remembered
            .filter(|position| position.is_finite() && *position >= 0.0)
            .map(|position| match length {
                // File edited since it was left (shortened/re-encoded): clamp old position to
                // `length * 0.99` instead of handing the player a position past EOF.
                Some(length) => position.min(length * 0.99),
                None => position,
            })
            .unwrap_or(0.0),
        AudioSeek::Start => 0.0,
        AudioSeek::Middle => length.map(|length| length / 2.0).unwrap_or(0.0),
        AudioSeek::Random => length.map(|length| length * pick).unwrap_or(0.0),
    }
}

/// Seconds remembered for `path`, sanitized to finite `>= 0.0`; `None` when absent. Lazily loads
/// the file on first call via `with_memory`.
fn remembered(path: &Path) -> Option<f64> {
    let key = key(path);

    with_memory(|memory| {
        memory
            .entries
            .get(&key)
            .map(|entry| entry.position)
            .filter(|position| position.is_finite() && *position >= 0.0)
    })
}

/// Record `path` at `position` seconds, set `dirty`, and write to disk immediately if this is the
/// first write or `FLUSH_INTERVAL` has elapsed since the last successful write.
///
/// CONTRACT: non-finite or negative `position` is ignored (no entry, no write). Caller gates on
/// `position_is_remembered` (`src/ui/preview_window/audio_engine.rs`), so non-Remember modes never
/// call this; this function itself does not check the mode.
pub fn remember(path: &Path, position: f64) {
    if !position.is_finite() || position < 0.0 {
        return;
    }

    let key = key(path);

    with_memory(|memory| {
        memory.entries.insert(
            key,
            Entry {
                position,
                used: now(),
            },
        );
        memory.dirty = true;

        if memory
            .written
            .is_none_or(|at| at.elapsed() >= FLUSH_INTERVAL)
        {
            write(memory);
        }
    });
}

/// Write the memory if `dirty`, ignoring `FLUSH_INTERVAL`.
///
/// Called unconditionally on hover end from
/// `src/ui/preview_window/video_playback.rs::stop_video_playback`. Even when not dirty,
/// `with_memory` lazily reads the file on first call.
pub fn flush() {
    with_memory(|memory| {
        if memory.dirty {
            write(memory);
        }
    });
}

/// Drop the process's in-memory entries after writing if `dirty`; away-flush entry point
/// (`src/app/away_flush.rs::flush_the_caches`).
///
/// CONTRACT: file stays on disk and `loaded = false`, so the next access re-reads it; if `write`
/// fails (`dirty` stays true) the entries are kept and the clear is skipped.
pub(crate) fn clear_memory() {
    if let Ok(mut memory) = MEMORY.lock() {
        if memory.dirty {
            write(&mut memory);
            if memory.dirty {
                return;
            }
        }
        memory.entries = HashMap::new();
        memory.entries.shrink_to_fit();
        memory.loaded = false;
    }
}

/// Lock `MEMORY` and run `ask`, lazily loading the file once.
///
/// GOTCHA: a poisoned lock does not propagate: `ask` runs against a throwaway empty `Memory`
/// (`loaded: true`), so a `remember` through it writes a file containing only that new entry.
fn with_memory<T>(ask: impl FnOnce(&mut Memory) -> T) -> T {
    let Ok(mut memory) = MEMORY.lock() else {
        // Poisoned lock (another thread panicked): answer with a throwaway empty map instead of
        // failing the hover; `remember` then overwrites the file with only its one entry.
        return ask(&mut Memory {
            entries: HashMap::new(),
            dirty: false,
            loaded: true,
            written: None,
        });
    };

    if !memory.loaded {
        memory.entries = read();
        memory.loaded = true;
    }

    ask(&mut memory)
}

/// Read and parse `memory_path()`; missing or unreadable file -> empty map.
fn read() -> HashMap<String, Entry> {
    let Ok(text) = std::fs::read_to_string(memory_path()) else {
        return HashMap::new();
    };

    parse(&text)
}

/// Parse memory text: one entry per line `key\tposition\tused` (epoch seconds). Blank lines and
/// `;` comments skipped; lines missing any field, with unparseable numbers, or with a non-finite
/// or negative position are dropped.
fn parse(text: &str) -> HashMap<String, Entry> {
    let mut entries = HashMap::new();

    for line in text.lines() {
        let line = line.trim();
        if line.is_empty() || line.starts_with(';') {
            continue;
        }

        let mut fields = line.split('\t');

        let Some(key) = fields.next().filter(|key| !key.is_empty()) else {
            continue;
        };
        let Some(position) = fields.next().and_then(|value| value.parse::<f64>().ok()) else {
            continue;
        };
        let Some(used) = fields.next().and_then(|value| value.parse::<u64>().ok()) else {
            continue;
        };
        if !position.is_finite() || position < 0.0 {
            continue;
        }

        entries.insert(key.to_string(), Entry { position, used });
    }

    entries
}

/// Persist the memory: `render` evicts over `MEMORY_LIMIT_BYTES`, text is written to
/// `seek.writing` beside `seek.txt` and renamed over it; on any failure returns leaving `dirty`
/// and `written` unchanged (a failed rename removes the scratch file).
///
/// Callers invoke only when `dirty`; `remember` additionally throttles by `FLUSH_INTERVAL`.
fn write(memory: &mut Memory) {
    let text = render(&mut memory.entries, MEMORY_LIMIT_BYTES);
    let path = memory_path();

    if let Some(folder) = path.parent() {
        if std::fs::create_dir_all(folder).is_err() {
            return;
        }
    }

    let scratch = path.with_extension("writing");
    if std::fs::write(&scratch, text.as_bytes()).is_err() {
        return;
    }
    if std::fs::rename(&scratch, &path).is_err() {
        let _ = std::fs::remove_file(&scratch);
        return;
    }

    memory.dirty = false;
    memory.written = Some(Instant::now());
}

/// Serialize `entries` to file text, mutating `entries` by evicting lowest `Entry.used` (oldest
/// left-off) until total line bytes <= `limit`. Output lines are sorted by key so the same map
/// renders identical bytes (same determinism as config writes).
/// XREF: `src/config/config/settings_io.rs::ordered_text` sorts config keys for the same reason.
///
/// UNIT: `limit` compares the sum of `key + line_rest(entry)` bytes; the fixed `;` header line is
/// not weighed, so the file on disk can exceed `limit` by the header length.
/// GOTCHA: the header string literal still spells the legacy `Volume → Audio Seek → Remember`
/// menu label; it is a data literal and must stay verbatim in a comment-only change.
fn render(entries: &mut HashMap<String, Entry>, limit: u64) -> String {
    if entries.is_empty() {
        return String::new();
    }

    // Weigh each entry by its on-disk bytes: key + `line_rest` (tabs, `{:.3}` position, `used`,
    // newline). The fixed `;` header line is deliberately not weighed.
    let weighed = |key: &str, entry: &Entry| key.len() as u64 + line_rest(entry).len() as u64;

    let mut order: Vec<(&str, u64)> = entries
        .iter()
        .map(|(key, entry)| (key.as_str(), entry.used))
        .collect();
    order.sort_unstable_by_key(|(_, used)| *used);

    // Drop oldest-first (ascending `used`) only until the byte total is back within `limit`; a
    // map already within limit loses nothing.
    let dropped: Vec<String> = {
        let mut over: u64 = entries
            .iter()
            .map(|(key, entry)| weighed(key, entry))
            .sum::<u64>()
            .saturating_sub(limit);
        let mut dropped = Vec::new();

        for (key, _) in order {
            if over == 0 {
                break;
            }
            if let Some(entry) = entries.get(key) {
                over = over.saturating_sub(weighed(key, entry));
                dropped.push(key.to_string());
            }
        }

        dropped
    };
    for key in &dropped {
        entries.remove(key);
    }

    let mut keys: Vec<&String> = entries.keys().collect();
    keys.sort_unstable();

    let mut text =
        String::from("; Where each sound was left off, for `Volume → Audio Seek → Remember`.\n");
    for key in keys {
        let entry = &entries[key.as_str()];
        text.push_str(key);
        text.push_str(&line_rest(entry));
    }

    text
}

/// Non-key part of an entry line: `\t{:.3}\t{used}\n`.
/// UNIT: position formatted with 3 decimals; `used` in epoch seconds.
fn line_rest(entry: &Entry) -> String {
    format!("\t{:.3}\t{}\n", entry.position, entry.used)
}

/// Memory key for `path`: 16 lowercase hex chars of `StableHasher` (SipHash-2-4, fixed keys)
/// over the lowercased lossy path string (`src/cache.rs::StableHasher`).
///
/// GOTCHA: only case-folded (`to_lowercase`); `/` vs `\` or trailing dots/spaces hash
/// differently. Hashing (not storing the path) keeps lines fixed width; no file stamp is included,
/// so a re-encoded file at the same path keeps its position and `planned` clamps it.
fn key(path: &Path) -> String {
    let mut hasher = crate::cache::StableHasher::new();
    path.to_string_lossy().to_lowercase().hash(&mut hasher);

    format!("{:016x}", hasher.finish())
}

/// Fraction in `0.0..1.0` for `AudioSeek::Random`.
///
/// WHY not seeded from path: two hovers of the same sound should differ. Source: Unix-epoch
/// nanoseconds XOR `DRAWN` counter * golden-ratio constant, hashed by `StableHasher`; clock alone
/// barely changes between hovers, counter alone repeats every run.
fn anywhere() -> f64 {
    static DRAWN: AtomicU64 = AtomicU64::new(0);

    let clock = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|since| since.as_nanos() as u64)
        .unwrap_or(0);
    let roll = clock
        ^ DRAWN
            .fetch_add(1, Ordering::Relaxed)
            .wrapping_mul(0x9E37_79B9_7F4A_7C15);

    let mut hasher = crate::cache::StableHasher::new();
    roll.hash(&mut hasher);

    // Top 53 bits fill a `double` mantissa exactly; dividing by 2^53 yields `[0.0, 1.0)` (never
    // 1.0).
    (hasher.finish() >> 11) as f64 / (1u64 << 53) as f64
}

/// Seconds since the Unix epoch (`0` if the clock is before it).
fn now() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|since| since.as_secs())
        .unwrap_or(0)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// All four `AudioSeek` modes map as named: Remember -> remembered; Start -> 0; Middle ->
    /// duration / 2; Random -> pick * duration.
    #[test]
    fn every_way_of_starting_a_sound_is_the_position_it_names() {
        let length = Some(200.0);

        assert_eq!(
            planned(AudioSeek::Remember, Some(42.0), length, 0.5),
            42.0,
            "a sound that was left somewhere starts where it was left"
        );
        assert_eq!(
            planned(AudioSeek::Remember, None, length, 0.5),
            0.0,
            "a sound nothing is remembered about starts at the beginning"
        );
        assert_eq!(
            planned(AudioSeek::Start, Some(42.0), length, 0.5),
            0.0,
            "and so does every sound, where the beginning is what was asked for"
        );
        assert_eq!(
            planned(AudioSeek::Middle, None, length, 0.5),
            100.0,
            "the middle of the file is half of what the probe read"
        );
        assert_eq!(
            planned(AudioSeek::Random, None, length, 0.25),
            50.0,
            "anywhere at all is the fraction of the file the roll landed at"
        );
    }

    /// Unknown (`None`), zero, or non-finite duration -> Middle/Random fall back to 0.0;
    /// Remember/Start need no length (Remember returns its stored position).
    #[test]
    fn a_sound_of_unknown_length_starts_at_the_beginning() {
        for seek in [AudioSeek::Middle, AudioSeek::Random] {
            assert_eq!(
                planned(seek, None, None, 0.5),
                0.0,
                "{seek:?} is a share of a length, and there is no length"
            );
            assert_eq!(
                planned(seek, None, Some(0.0), 0.5),
                0.0,
                "and a file that says it lasts no time at all is one with no middle either"
            );
        }

        assert_eq!(
            planned(AudioSeek::Remember, Some(30.0), None, 0.5),
            30.0,
            "what is remembered about a file is a position rather than a share of one"
        );
    }

    /// Remembered position past a known duration clamps to `duration * 0.99` (900 in 120 ->
    /// 118.8); negative or non-finite remembered position -> 0.0.
    #[test]
    fn a_remembered_position_is_brought_into_the_file_it_is_about() {
        assert_eq!(
            planned(AudioSeek::Remember, Some(900.0), Some(120.0), 0.5),
            118.8,
            "a position past the end of a shortened file is brought back inside it"
        );
        assert_eq!(
            planned(AudioSeek::Remember, Some(-4.0), Some(120.0), 0.5),
            0.0,
            "and a position that is not one is not one to hand a player"
        );
    }

    /// `anywhere()` always returns a value in `0.0..1.0` (never 1.0, which would be the end of
    /// the sound when multiplied by its length).
    #[test]
    fn a_roll_lands_inside_the_file() {
        for _ in 0..64 {
            let roll = anywhere();
            assert!(
                (0.0..1.0).contains(&roll),
                "a roll is a fraction of the file, and this one is {roll}"
            );
        }
    }

    /// Round trip: `parse` -> `render` -> `parse` yields the same map, and `render` output starts
    /// with the `;` self-description line.
    #[test]
    fn the_memory_is_written_as_the_file_it_is_read_back_from() {
        let held = parse("6f1c0a4b9d2e3f40\t12.500\t1700000000\n");
        let entry = held["6f1c0a4b9d2e3f40"];
        assert_eq!(entry.position, 12.5);
        assert_eq!(entry.used, 1_700_000_000);

        let mut entries = held.clone();
        let text = render(&mut entries, MEMORY_LIMIT_BYTES);
        assert_eq!(
            parse(&text),
            held,
            "a file written out by this app is one it reads back as itself"
        );
        assert!(
            text.starts_with(';'),
            "and it says what it is, since it is a file a person may find: {text}"
        );
    }

    /// `parse` keeps only lines with all three fields (`key`, non-negative finite `position`,
    /// `used`) and drops comments, blank lines and malformed lines.
    #[test]
    fn a_line_the_memory_cannot_read_is_dropped() {
        let held = parse(
            "; a comment\n\
             \n\
             nonsense\n\
             6f1c0a4b9d2e3f40\tnothing\t1700000000\n\
             6f1c0a4b9d2e3f41\t12.500\n\
             6f1c0a4b9d2e3f42\t-3.0\t1700000000\n\
             6f1c0a4b9d2e3f43\t8.000\t1700000000\n",
        );

        assert_eq!(
            held.len(),
            1,
            "only the line that says all three of its fields is one: {held:?}"
        );
        assert!(held.contains_key("6f1c0a4b9d2e3f43"));
    }

    /// `remember` + `flush` writes `memory_path()`; `parse` reads the 42.5 position back and
    /// `remembered` returns it in memory; a non-finite position (`NaN`) is ignored.
    #[test]
    fn a_remembered_position_is_written_where_the_next_run_reads_it() {
        let path = Path::new(r"C:\Music\track.flac");
        let _ = std::fs::remove_file(memory_path());

        assert_eq!(
            remembered(path),
            None,
            "a file nothing has been listened to is one nothing is remembered about"
        );

        remember(path, 42.5);
        flush();

        let written = std::fs::read_to_string(memory_path()).expect("the memory, as written");
        assert_eq!(
            parse(&written).get(&key(path)).map(|entry| entry.position),
            Some(42.5),
            "what the memory is written as is what it is read back from: {written}"
        );
        assert_eq!(
            remembered(path),
            Some(42.5),
            "and what it answers with is the position the file was left at"
        );

        // A position that is not one — a player that never started, a deck that reports
        // nonsense — is not one anything is remembered about either.
        let nonsense = Path::new(r"C:\Music\nothing playing.mp3");
        remember(nonsense, f64::NAN);
        assert_eq!(remembered(nonsense), None);

        let _ = std::fs::remove_file(memory_path());
    }

    /// `render` eviction: a generous `limit` (4096 B) keeps all four entries (header + 4 lines);
    /// a `limit` of exactly two lines keeps the two newest `used` entries (`...02`, `...03`) and
    /// drops oldest-first. Production ceiling is `MEMORY_LIMIT_BYTES` (1 GiB).
    #[test]
    fn the_ceiling_gives_up_what_was_left_off_longest_ago() {
        let sound = |index: u64| {
            (
                format!("{index:016x}"),
                Entry {
                    position: index as f64,
                    used: 1_700_000_000 + index,
                },
            )
        };
        let mut entries: HashMap<String, Entry> = (0..4).map(sound).collect();

        // A memory with room for all four keeps all four.
        let text = render(&mut entries, 4096);
        assert_eq!(
            entries.len(),
            4,
            "nothing is given up where everything fits"
        );
        assert_eq!(text.lines().count(), 5, "a header and one line per sound");

        // And one with room for two keeps the two that were left off most recently.
        let mut entries: HashMap<String, Entry> = (0..4).map(sound).collect();
        let line = line_rest(&entries["0000000000000000"]).len() as u64 + 16;
        let text = render(&mut entries, line * 2);

        let mut kept: Vec<&String> = entries.keys().collect();
        kept.sort();
        assert_eq!(
            kept,
            vec!["0000000000000002", "0000000000000003"],
            "the sounds left off longest ago are the ones a memory at the ceiling forgets"
        );
        assert_eq!(
            text.lines().filter(|line| !line.starts_with(';')).count(),
            2,
            "and what is written is only what the ceiling has room for: {text}"
        );
    }
}
