//! What a sound file is, and which of the two players this machine has for it.
//!
//! `Player` is a per-file, per-machine answer rather than list membership: Windows' media engine
//! where its decoders reach the format, FFmpeg's `ffplay` where they do not. `Track` carries that
//! answer plus the card's facts; it is measured once per file version and held for the hovers
//! that follow — and for as long as a card is on screen, which is why a full memo evicts the
//! least recently asked file, never the newest (see `make_room`).
//!
//! The two players are asked different questions. Windows' engine must hand back *decoded* PCM on
//! the file's first audio stream, so a yes means a registered decoder exists for the codec.
//! FFmpeg's side is gated only on `codecs::ffprobe_available`
//! (`src/formats/codecs.rs::ffprobe_available`); a format it cannot read is a file whose `ffprobe`
//! report names no audio stream (the same `None` as no probe). The player choice is settled by
//! `probe_audio_track` / `probe_audio_track_briefly`
//! (`src/ui/preview_window/audio_engine.rs`), which run off the preview thread; this module only
//! keeps the answer.
//!
//! Also here: the gain that brings a file's measured loudness to the level the tray's `Normalize`
//! plays at, where measured (see `gain`) — also a fact about the file, also not measured twice.
//!
//! Deliberately not here: playback position. That belongs to the running player (Windows' engine
//! session, `src/readers/video_player/session.rs::Session`, or the FFmpeg player's wall clock),
//! and the remembered per-file start point lives in `src/readers/audio_seek.rs`.

use crate::formats::head;
use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::path::Path;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Mutex;

mod disk;

/// Which of the two engines plays a file.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Player {
    /// Windows' media engine, in this app's own process: the engine that plays a video's frames
    /// plays a sound's too, with no frame drawn (`src/readers/video_player.rs::play_audio`).
    Native,
    /// FFmpeg's `ffplay` in a separate windowless process: `-nodisp -autoexit`
    /// (`src/ui/preview_window/audio_engine.rs::start_audio_player`).
    Ffmpeg,
}

/// What a sound file is, as far as a preview is concerned: which engine plays it and the facts the
/// card is drawn with.
///
/// Every fact but the player is optional and is left out rather than guessed: a container that
/// does not state a length draws a card with no clock unless the running Native engine answers a
/// duration (`src/ui/preview_window/audio_engine.rs::native_length`, `video_player::duration`),
/// and a codec with no friendly label falls back to the extension's name
/// (`src/text/audio_preview/card.rs::facts_of`).
#[derive(Debug, Clone, PartialEq)]
pub struct Track {
    pub player: Player,
    /// Friendly codec label (`FLAC`, `MP3`, `Vorbis`, ...) where the probe named one
    /// (`src/ui/preview_window/audio_engine.rs::codec_label`,
    /// `src/readers/video_player/frame_copy.rs::codec_name`).
    pub codec: Option<String>,
    /// UNIT: sample rate in Hz (samples per second) as the probe states it.
    pub rate: Option<u32>,
    /// UNIT: channel count.
    pub channels: Option<u16>,
    /// UNIT: average bitrate in bits per second.
    pub bitrate: Option<u32>,
    /// UNIT: duration in seconds.
    pub duration: Option<f64>,
}

/// What a probe has said about a file: nothing where it has not been asked (or its read found
/// nothing usable), and what the machine plays where it has.
///
/// No third answer exists on purpose: a read that found nothing to play is *not held*, because it
/// is a fact about one read rather than about the file — a player this machine lacks, a codec its
/// decoders do not reach, a prober absent from `PATH` during a sweep. Held as terminal, it ended
/// the file for the rest of the run: no card, no player, and every playlist row left with only
/// extension and size (see `remember`).
///
/// So `NotAsked` covers "nothing has looked" and "the read found nothing usable"; both mean ask
/// again. The asking is bounded by the gates that call `ask`: one ask per hover, one per pin
/// attempt, one per sweep item, never a retry inside one event (see
/// `src/ui/preview_window/dimensions.rs::audio_box`,
/// `src/ui/preview_window/video_probe.rs::probe_video_geometry`,
/// `src/ui/preview_window/pin_playlist.rs::start_the_prober`).
#[derive(Debug, Clone, PartialEq)]
pub enum Probed {
    /// No probe has run for the file, the probe found nothing a preview can use, or the entry was
    /// evicted to make room (see `make_room`).
    ///
    /// All three collapse to one answer on purpose: a hover measures the file again, and a card
    /// that gets this has nothing to lay out (`src/ui/preview_window/audio_engine.rs::audio_card`)
    /// — which is why eviction drops the least recently asked file, never the file a card is
    /// showing.
    NotAsked,
    /// This machine plays the file, and this is what the file holds.
    Track(Track),
}

/// One memo entry: the answer and the `ASKS` stamp of its last read or write, for LRU eviction.
struct Held<T> {
    answer: T,
    used: u64,
}

/// Monotonic per-run ask counter; the LRU stamp for both memos, assigned on every read and write.
///
/// A counter rather than a clock: two files asked inside the same millisecond must still rank,
/// and `Relaxed` suffices because only uniqueness and total order matter.
static ASKS: AtomicU64 = AtomicU64::new(0);

/// Stamp for an ask being made now.
fn asked() -> u64 {
    ASKS.fetch_add(1, Ordering::Relaxed)
}

/// Evict from a memo over its bound: one entry per call, the least recently asked (`used` min).
///
/// WHY not clear the map: every question a preview asks about a sound is asked while the sound is
/// on screen — the card's facts at its 4 Hz repaint
/// (`src/ui/preview_window/audio_engine.rs::AUDIO_CARD_REPAINT`), the bar's press-to-length share
/// (`src/ui/preview_window/pin_chrome_layout.rs::settle_pinned_audio_seek`), which player a key
/// acts on (`src/ui/preview_window/audio_engine.rs::playing_player`,
/// `src/ui/preview_window/pin_playback.rs::toggle_pinned_audio`) — and each read re-stamps `used`,
/// so the on-screen file is the most recently asked and the last to go.
///
/// GOTCHA: clearing on overflow dropped the on-screen file to `Probed::NotAsked`: `audio_card`
/// returns `None` (clock and bar gone), `settle_pinned_audio_seek` finds no length,
/// `toggle_pinned_audio` toggles nothing, and a pin walk steps over the file because
/// `load_audio_card` yields no media for it (`src/ui/preview_window/pin_install.rs::refuse_pinned_media`).
/// Eviction must never target the most recently asked entry.
fn make_room<T>(held: &mut HashMap<head::Key, Held<T>>, bound: usize) {
    while held.len() > bound {
        let Some(oldest) = held
            .iter()
            .min_by_key(|(_, answer)| answer.used)
            .map(|(key, _)| key.clone())
        else {
            break;
        };

        held.remove(&oldest);
    }
}

/// Answer memo for probed sounds, keyed by `head::Key` (`src/formats/head.rs::Key`: path + mtime +
/// length, so a re-saved file misses). Only `Track` answers are stored, never a negative result
/// (see `Probed`).
static PROBED: Lazy<Mutex<HashMap<head::Key, Held<Track>>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// Memo bound for `PROBED`: one large music folder swept whole fits (a few hundred bytes per
/// entry, so a few hundred KB), because a sweep that evicts its own answers makes its rows lose
/// the facts they were just given (see `make_room`).
const TRACKS_MAX_ENTRIES: usize = 4096;

/// What a probe has said about `path`, or `NotAsked` where nothing is held.
///
/// A hit re-stamps `used` (LRU touch): the on-screen card's 4 Hz reads keep its entry alive
/// against a sweep (see `make_room`). A poisoned lock also answers `NotAsked`.
pub fn probed(path: &Path) -> Probed {
    let key = head::key(path);

    let Ok(mut held) = PROBED.lock() else {
        return Probed::NotAsked;
    };

    // LRU touch on read: this is what keeps the on-screen card's file ahead of a sweep's entries.
    let Some(found) = held.get_mut(&key) else {
        return Probed::NotAsked;
    };
    found.used = asked();

    Probed::Track(found.answer.clone())
}

/// The `Track` a player would be started from, where there is one to start.
pub fn playable(path: &Path) -> Option<Track> {
    match probed(path) {
        Probed::Track(track) => Some(track),
        Probed::NotAsked => None,
    }
}

/// Resolve this file's answer, probing only where nothing is held: run memo (`probed`) first, the
/// previous run's disk entry (`disk::entry`) second, `read` last.
///
/// Every gate that would otherwise probe goes through this (see
/// `src/ui/preview_window/dimensions.rs::audio_box`,
/// `src/ui/preview_window/video_probe.rs::probe_video_geometry`,
/// `src/ui/preview_window/pin_playlist.rs::start_the_prober`), so a file read in an earlier run
/// is answered from disk with nothing started.
pub fn ask(path: &Path, read: impl FnOnce() -> Option<Track>) -> Option<Track> {
    if let Probed::Track(track) = probed(path) {
        return Some(track);
    }

    // Disk hit: promote to the run memo only, no re-write (it is already on disk; see `disk::entry`).
    if let Some(track) = disk::entry(path) {
        hold(path, track.clone());
        return Some(track);
    }

    // A read that found nothing writes nothing, in memory or on disk (see `remember`).
    let track = read()?;
    remember(path, track.clone());

    Some(track)
}

/// Hold what a probe found for `path`; a probe that found nothing never calls this.
///
/// Only a `Track` can be stored, so an empty read leaves the file `NotAsked` and the next ask
/// reads it again instead of being told for the rest of the run that the machine cannot play it.
/// These are the answers `audio_card` and `start_audio_playback_at` read to decide a file can be
/// previewed (`src/ui/preview_window/audio_engine.rs::{audio_card, start_audio_playback_at}`), so
/// the memo only ever holds what a preview can use. Both levels are written: run memo (`hold`) and
/// disk entry (`disk::store`).
///
/// CONTRACT: runs on the caller's thread — hover measure (`dimensions.rs::audio_box`), video
/// geometry probe (`video_probe.rs::probe_video_geometry`), playlist prober
/// (`pin_playlist.rs::start_the_prober`) — never the preview tick, which must not wait on a disk
/// write.
pub fn remember(path: &Path, track: Track) {
    hold(path, track.clone());
    disk::store(path, &track);
}

/// Run-memo half of `remember`: insert into `PROBED`, nothing written elsewhere.
fn hold(path: &Path, track: Track) {
    let key = head::key(path);

    if let Ok(mut held) = PROBED.lock() {
        // ORDER: insert before `make_room` so the fresh entry (newest `used` stamp) is never the
        // one evicted; trimming first would evict the oldest while still at the bound.
        held.insert(
            key,
            Held {
                answer: track,
                used: asked(),
            },
        );
        make_room(&mut held, TRACKS_MAX_ENTRIES);
    }
}

/// Serialises every test that touches either memo for its whole run: `PROBED`/`GAINS` are
/// process-wide in the test binary, and two tests at once would let one test's sweep evict the
/// file another test's card is asking for. Shared with `src/readers/audio_track/disk/tests.rs`;
/// see the pin suite's counterpart `src/ui/preview_window/pin_window.rs::PIN_TESTS_ONE_AT_A_TIME`.
#[cfg(test)]
static ONE_AT_A_TIME: Mutex<()> = Mutex::new(());

/// Gain memo: the linear loudness-normalization factor that brings a file's measured loudness to
/// the tray's `Normalize` target, keyed by `head::Key`.
///
/// UNIT: linear amplitude multiplier, applied as ffplay's `-af volume=<gain>` filter
/// (`src/ui/preview_window/audio_engine.rs::audio_gain_filter`) on top of the tray volume, which
/// reaches the player through its mixer session
/// (`src/ui/preview_window/audio_session.rs::ask_the_mixer`).
///
/// Held per file version like `PROBED`, but measured at a different moment by a different
/// question: a track is what the machine has for the file, a gain is what the file asks for — so
/// one can exist without the other (see `gain`).
static GAINS: Lazy<Mutex<HashMap<head::Key, Held<f64>>>> = Lazy::new(|| Mutex::new(HashMap::new()));

/// Memo bound for `GAINS` (smaller than `TRACKS_MAX_ENTRIES`; same LRU reasoning as `make_room`):
/// a sweep fills it a file at a time, and the file a player is being started with was touched
/// last.
const GAINS_MAX_ENTRIES: usize = 512;

/// The gain measured for this file, where one has been measured; `None` means unmeasured.
///
/// CONTRACT: `None` is not `Some(1.0)`. `None` = nothing measured: `start_audio_playback_at` plays
/// the file as it holds and spawns the measurement for the next hover. `Some(gain)` = measured,
/// including `Some(1.0)` for a file already at target and for silence (whose meter answers nothing
/// and `finish_gain_scan` stores as `1.0`): played through the FFmpeg filter like any measured
/// file. So mistaking one for the other does not change what is heard (see
/// `src/ui/preview_window/audio_engine.rs::{spawn_gain_scan, finish_gain_scan, player_for_gain,
/// start_audio_playback}`).
///
/// A hit re-stamps `used` (LRU touch): a player being started reads its gain here (see
/// `make_room`).
pub fn gain(path: &Path) -> Option<f64> {
    let key = head::key(path);

    // LRU touch on read: a gain a player is being started with must not be evicted, or the next
    // start loses the filter and re-measures the file.
    let mut held = GAINS.lock().ok()?;
    let found = held.get_mut(&key)?;
    found.used = asked();

    Some(found.answer)
}

/// Store the gain measured for `path` (linear amplitude factor; see `GAINS`).
pub fn remember_gain(path: &Path, gain: f64) {
    let key = head::key(path);

    if let Ok(mut held) = GAINS.lock() {
        held.insert(
            key,
            Held {
                answer: gain,
                used: asked(),
            },
        );
        make_room(&mut held, GAINS_MAX_ENTRIES);
    }
}

/// Drop the in-memory track and gain memos; the away flush calls this
/// (`src/app/away_flush.rs::flush_the_caches`). The next sound is probed and (if normalized)
/// measured again. CONTRACT: only memory goes — the disk memo (`disk`) is untouched and still
/// answers `ask`.
pub(crate) fn clear_memos() {
    if let Ok(mut held) = PROBED.lock() {
        held.clear();
        held.shrink_to_fit();
    }
    if let Ok(mut held) = GAINS.lock() {
        held.clear();
        held.shrink_to_fit();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A unique path no probe has run for (`case`/`nth` keep tests from colliding in the memos).
    ///
    /// A missing file keys as `Key { path, modified: None, len: 0 }`
    /// (`src/formats/head.rs::key`), the same key an existing-but-unreadable file yields.
    fn a_file(case: &str, nth: usize) -> std::path::PathBuf {
        std::env::temp_dir()
            .join("rust-hover-preview-audio-track")
            .join(case)
            .join(format!("{nth}.flac"))
    }

    /// A playable sound track with a duration the card's bar is a share of.
    fn a_track(duration: f64) -> Track {
        Track {
            player: Player::Ffmpeg,
            codec: Some("FLAC".to_string()),
            rate: Some(44_100),
            channels: Some(2),
            bitrate: Some(900_000),
            duration: Some(duration),
        }
    }

    /// An on-screen card's file survives a sweep past the bound: the card re-reads its track at
    /// 4 Hz between hovers (see `make_room`), which keeps it the most recently used entry.
    #[test]
    fn a_file_the_card_on_screen_is_drawn_for_is_the_one_a_full_memo_does_not_give_up() {
        let _one = ONE_AT_A_TIME.lock();
        let on_screen = a_file("on-screen", 0);

        remember(&on_screen, a_track(180.0));

        for nth in 0..=TRACKS_MAX_ENTRIES {
            remember(&a_file("swept", nth), a_track(180.0));

            // What the preview loop does to the file it is showing, 4 times a second, between
            // every other pair of hovers.
            assert!(probed(&on_screen) == Probed::Track(a_track(180.0)));
        }

        assert_eq!(
            probed(&on_screen),
            Probed::Track(a_track(180.0)),
            "the file a card is drawn for keeps its track while a folder is walked past the bound"
        );
        assert_eq!(
            probed(&a_file("swept", 0)),
            Probed::NotAsked,
            "and the file that sweep reached first is the one the bound gives up"
        );
    }

    /// What every gate does: one ask per event, and a re-read only where the answer was not
    /// usable; never two reads inside one event (see
    /// `src/ui/preview_window/dimensions.rs::audio_box`,
    /// `src/ui/preview_window/video_probe.rs::probe_video_geometry`,
    /// `src/ui/preview_window/pin_playlist.rs::start_the_prober`).
    fn ask_once(
        path: &Path,
        read: impl FnOnce() -> Option<Track>,
        reads: &mut usize,
    ) -> Option<Track> {
        if matches!(probed(path), Probed::NotAsked) {
            *reads += 1;

            if let Some(track) = read() {
                remember(path, track);
            }
        }

        playable(path)
    }

    /// A read that found nothing is not stored: the memo holds only `Track` (see `remember`), so
    /// every gate's `ask` re-reads a `NotAsked` file. Holding an emptiness would end the file for
    /// the run — no card, no player, and playlist rows with extension and size only.
    #[test]
    fn a_read_that_found_nothing_is_not_held_and_the_next_ask_reads_the_file_again() {
        let _one = ONE_AT_A_TIME.lock();
        let path = a_file("nothing-found", 0);
        let mut reads = 0;

        assert_eq!(ask_once(&path, || None, &mut reads), None);
        assert_eq!(
            probed(&path),
            Probed::NotAsked,
            "a file nothing could be read from is a file nothing has answered for"
        );

        // The same file asked about again — next hover, next sweep — is read again, and what this
        // read finds is what is held.
        assert_eq!(
            ask_once(&path, || Some(a_track(240.0)), &mut reads),
            Some(a_track(240.0))
        );
        assert_eq!(
            reads, 2,
            "the read that found nothing was not kept, so the file was read a second time"
        );

        // A file with a track answers from the memo: one read, however many asks.
        assert_eq!(
            ask_once(
                &path,
                || panic!("a file with a track was read again"),
                &mut reads
            ),
            Some(a_track(240.0))
        );
        assert_eq!(
            reads, 2,
            "a track is held, and every ask after it is answered from the memo"
        );
    }

    /// A folder swept whole must keep every answer it fills the memo with; evicting an answer
    /// while its folder is still being read leaves a row without the facts it was just drawn from
    /// (`src/text/pin_chrome/playlist.rs::playlist_row`).
    #[test]
    fn a_folder_swept_past_the_old_bound_keeps_every_answer_it_landed() {
        let _one = ONE_AT_A_TIME.lock();
        let swept = TRACKS_MAX_ENTRIES.min(1_500);

        for nth in 0..swept {
            remember(&a_file("wide-sweep", nth), a_track(200.0));
        }

        assert!(
            swept > 512,
            "this folder is wider than the bound this memo had: {swept}"
        );

        for nth in 0..swept {
            assert_eq!(
                probed(&a_file("wide-sweep", nth)),
                Probed::Track(a_track(200.0)),
                "row {nth} of a folder swept whole keeps its own answer"
            );
        }
    }

    /// The same LRU protection for `GAINS`: `start_audio_playback` reads the gain of the file it
    /// is about to play; losing it starts the next player without the gain filter and forces a
    /// re-measure.
    #[test]
    fn a_gain_a_player_is_being_started_with_is_the_one_a_full_memo_does_not_give_up() {
        let _one = ONE_AT_A_TIME.lock();
        let on_screen = a_file("normalized", 0);

        remember_gain(&on_screen, 4.0);

        for nth in 0..=GAINS_MAX_ENTRIES {
            remember_gain(&a_file("normalized-swept", nth), 1.0);

            // What `start_audio_playback` reads for the file it is about to play.
            assert_eq!(gain(&on_screen), Some(4.0));
        }

        assert_eq!(
            gain(&on_screen),
            Some(4.0),
            "the gain a sound is played at survives a folder walked past the bound"
        );
    }

    /// Memo bounds are hard caps: evicting one at a time is not licence to exceed them.
    #[test]
    fn a_memo_asked_to_hold_more_than_its_bound_holds_no_more_than_its_bound() {
        let _one = ONE_AT_A_TIME.lock();

        for nth in 0..(TRACKS_MAX_ENTRIES + 8) {
            remember(&a_file("overflow", nth), a_track(10.0));
            remember_gain(&a_file("overflow", nth), 1.0);
        }

        assert!(
            PROBED.lock().expect("the memo's own lock").len() <= TRACKS_MAX_ENTRIES,
            "a memo given twice its bound holds no more than its bound: {}",
            PROBED.lock().expect("the memo's own lock").len()
        );
        assert!(
            GAINS.lock().expect("the memo's own lock").len() <= GAINS_MAX_ENTRIES,
            "a memo given twice its bound holds no more than its bound: {}",
            GAINS.lock().expect("the memo's own lock").len()
        );
    }

    /// The away flush drops both sound memos; the next ask reads the file again.
    #[test]
    fn the_away_flush_gives_both_sound_memos_back() {
        let _one = ONE_AT_A_TIME.lock();
        let path = a_file("cleared", 0);
        remember(&path, a_track(120.0));
        remember_gain(&path, 3.0);
        assert!(matches!(probed(&path), Probed::Track(_)));
        assert_eq!(gain(&path), Some(3.0));

        clear_memos();

        assert_eq!(
            probed(&path),
            Probed::NotAsked,
            "the probed track is no longer held in memory"
        );
        assert_eq!(
            gain(&path),
            None,
            "and the measured gain is not held either"
        );
    }
}
