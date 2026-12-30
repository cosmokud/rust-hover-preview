//! Video-name lists and the one list question that reads file bytes.
//!
//! Two rows hold video names: `[video]` (`lists::VIDEO`, names the native media engine may be
//! asked to play) and `[ffmpeg]` (`lists::FFMPEG`, FFmpeg-only names). Both live in
//! `src/formats/lists/list_store.rs`; row membership picks the engine, not the kind.
//!
//! GOTCHA: `ts`/`mts` are also TypeScript names in `[text] extensions`, so a real file of
//! either name is settled by `has_mpegts_packets` (`looks_like_mpegts` opens the file); a
//! non-MPEG-TS file falls through to `Text`. Both video rows are asked together for every
//! "what is this file" question (`routing::claim_video`, `matches_any_video_list`).

use crate::config::config::AppConfig;
use crate::CONFIG;
use std::fs::File;
use std::io::Read;
use std::path::Path;

// MPEG-TS probe: 0x47 sync byte at the start of `MPEGTS_SYNC_RUN` consecutive packets.
// UNIT: packet sizes 188 (MPEG-TS), 192 (M2TS, 4-byte timecode prefix), 204 (16-byte FEC);
// probe window is 2048 bytes from offset 0, covering every start offset `0..size`.
const MPEGTS_SYNC_BYTE: u8 = 0x47;
const MPEGTS_PACKET_SIZES: [usize; 3] = [188, 192, 204];
const MPEGTS_SYNC_RUN: usize = 4;
const MPEGTS_PROBE_BYTES: usize = 2048;

// GOTCHA: also TypeScript extensions in `[text] extensions`; these two names require
// `looks_like_mpegts` (a `File::open`) instead of list membership alone.
const TYPESCRIPT_SHARED_EXTENSIONS: &[&str] = &["ts", "mts"];

/// One list's answer for an already-looked-up extension: membership, except `ts`/`mts` which
/// require `looks_like_mpegts` (opens the file).
fn list_matches_video(extension: &str, path: &Path, extensions: &[String]) -> bool {
    if !extensions
        .iter()
        .any(|claimed| claimed.as_str() == extension)
    {
        return false;
    }

    if TYPESCRIPT_SHARED_EXTENSIONS.contains(&extension) {
        return looks_like_mpegts(path);
    }

    true
}

/// One list's name-only answer for an already-looked-up extension: membership, never reads the
/// file (unlike [`list_matches_video`]).
fn list_claims_video_name(extension: &str, extensions: &[String]) -> bool {
    extensions
        .iter()
        .any(|claimed| claimed.as_str() == extension)
}

/// Whether either video list claims `path`; checks `config.excludes(path)` first.
///
/// CONTRACT: `ts`/`mts` are opened (`looks_like_mpegts`): an MPEG-TS packet run answers true, a
/// missing/unreadable file or non-MPEG-TS file answers false and falls through to `Text`.
/// INVARIANT: never call with the `CONFIG` guard held — the `ts`/`mts` probe does `File::open`
/// on a possibly slow volume (`src/formats/routing.rs::kind_of` / `named_as` `Videos` arm carry
/// the same rule; `src/ui/preview_window/engine_render.rs::previewed_as` debug-asserts against
/// `Videos` because its callers hold the guard). Callers with lists already cloned use
/// [`matches_any_video_list_in`].
/// Reads `lists::VIDEO.entries`/`lists::FFMPEG.entries` (configuration fields via row accessors).
pub fn matches_any_video_list(path: &Path, config: &AppConfig) -> bool {
    if config.excludes(path) {
        return false;
    }

    // Single `lookup_extension` (allocates a lowered String) shared by both lists.
    let Some(extension) = crate::formats::text_formats::lookup_extension(path) else {
        return false;
    };

    list_matches_video(
        &extension,
        path,
        crate::formats::lists::VIDEO.entries(config),
    ) || list_matches_video(
        &extension,
        path,
        crate::formats::lists::FFMPEG.entries(config),
    )
}

/// [`matches_any_video_list`] against already-cloned lists; no excludes check.
///
/// INVARIANT: opens `ts`/`mts` (`looks_like_mpegts`), so the caller must not hold `CONFIG`
/// across it. `is_video_file` is the caller with no list of its own: it clones
/// `video_extensions`/`ffmpeg_extensions` under the guard, drops the guard, then asks here.
/// WHY split: holding the process-wide `CONFIG` lock across that `File::open` stalls the hook
/// tick (`tick_ms`, default 15 ms), tray, preview message pump and engines for the volume's
/// latency.
pub fn matches_any_video_list_in(path: &Path, video: &[String], ffmpeg: &[String]) -> bool {
    // One `lookup_extension` shared by both lists.
    let Some(extension) = crate::formats::text_formats::lookup_extension(path) else {
        return false;
    };

    list_matches_video(&extension, path, video) || list_matches_video(&extension, path, ffmpeg)
}

/// Name-only form of [`matches_any_video_list`]: list membership for both lists, never reads
/// the file. Unlike it, does NOT check `config.excludes(path)` (callers apply exclusions).
pub fn claims_any_video_name(path: &Path, config: &AppConfig) -> bool {
    claims_any_video_name_in(
        path,
        crate::formats::lists::VIDEO.entries(config),
        crate::formats::lists::FFMPEG.entries(config),
    )
}

/// [`claims_any_video_name`] against already-held lists; no excludes check, no `File::open`.
///
/// A caller holding the `CONFIG` guard may call this directly (or `claims_any_video_name` with
/// `&config`); it must NOT call [`matches_any_video_list`]/[`matches_any_video_list_in`],
/// which open `ts`/`mts`.
pub fn claims_any_video_name_in(path: &Path, video: &[String], ffmpeg: &[String]) -> bool {
    // One `lookup_extension` shared by both lists.
    let Some(extension) = crate::formats::text_formats::lookup_extension(path) else {
        return false;
    };

    list_claims_video_name(&extension, video) || list_claims_video_name(&extension, ffmpeg)
}

/// Whether `extensions` (the `[video]` row's list) claims `path` by NAME only: `ts`/`mts`
/// answer from list membership, no `File::open`.
///
/// Caller: `src/ui/preview_window/video_hw.rs::named_in_the_video_list`, the name gate before
/// `video_player::plays` opens the file (a `[ffmpeg]`-only name is never opened by the native
/// engine). No `config.excludes` check here.
pub fn claims_video_name(path: &Path, extensions: &[String]) -> bool {
    let Some(extension) = crate::formats::text_formats::lookup_extension(path) else {
        return false;
    };

    list_claims_video_name(&extension, extensions)
}

/// Whether the configured video lists claim `path`; does NOT check `PreviewType::Videos`
/// enabled gate.
///
/// Locks `CONFIG` itself because the hook tick carries only a `HookConfigSnapshot` (plain copied
/// fields, no list data; see `src/shell/explorer_hook/main_loop.rs::run_explorer_hook`). Clones
/// `video_extensions` and `ffmpeg_extensions` — two `Vec<String>` — drops the guard, then calls
/// [`matches_any_video_list_in`]; the guard must be gone before the `ts`/`mts` `File::open`, or
/// the tray, preview pump and every engine wait on the process-wide lock for the volume's latency.
/// ORDER: excludes check under the guard; `!excluded && matches_any_video_list_in(...)`.
/// Callers: `video_hover_guard_until` sites in
/// `src/shell/explorer_hook/main_loop.rs`. Poisoned `CONFIG` lock -> `false`.
pub fn is_video_file(path: &Path) -> bool {
    let Ok(config) = CONFIG.lock() else {
        return false;
    };

    let excluded = config.excludes(path);
    let video = config.video_extensions.clone();
    let ffmpeg = config.ffmpeg_extensions.clone();
    drop(config);

    !excluded && matches_any_video_list_in(path, &video, &ffmpeg)
}

/// Whether `path` reads as an MPEG-TS packet run in its first `MPEGTS_PROBE_BYTES` bytes.
/// GOTCHA: missing/unreadable file -> `false` (nonexistent `ts`/`mts` answers as TypeScript).
fn looks_like_mpegts(path: &Path) -> bool {
    let mut file = match File::open(path) {
        Ok(file) => file,
        Err(_) => return false,
    };

    let mut probe = [0u8; MPEGTS_PROBE_BYTES];
    match file.read(&mut probe) {
        Ok(read) => has_mpegts_packets(&probe[..read]),
        Err(_) => false,
    }
}

/// Whether `probe` holds `MPEGTS_SYNC_RUN` `0x47` bytes spaced by one of
/// `MPEGTS_PACKET_SIZES`, starting in `0..size`; `false` when shorter than 4 packet starts.
/// UNIT: byte offsets from probe start; packet sizes 188/192/204 bytes.
pub(crate) fn has_mpegts_packets(probe: &[u8]) -> bool {
    MPEGTS_PACKET_SIZES.iter().any(|&size| {
        let span = size * (MPEGTS_SYNC_RUN - 1);
        if probe.len() <= span {
            return false;
        }

        let last_start = (probe.len() - span - 1).min(size - 1);
        (0..=last_start).any(|start| {
            (0..MPEGTS_SYNC_RUN).all(|packet| probe[start + packet * size] == MPEGTS_SYNC_BYTE)
        })
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::PathBuf;

    /// `DEFAULT_VIDEO_EXTENSIONS` + `DEFAULT_FFMPEG_EXTENSIONS` partition
    /// `VIDEO_EXTENSIONS_BEFORE_THE_SPLIT`: disjoint, union-equal, same combined length.
    /// Guarantees the list split drops no name and native never gains a name it wasn't asked for.
    #[test]
    fn the_two_video_lists_partition_the_one_list_they_were() {
        let before = crate::formats::text_formats::sanitize_extension_list(
            crate::formats::lists::VIDEO_EXTENSIONS_BEFORE_THE_SPLIT,
        );
        let native = crate::formats::text_formats::sanitize_extension_list(
            crate::formats::lists::DEFAULT_VIDEO_EXTENSIONS,
        );
        let ffmpeg = crate::formats::text_formats::sanitize_extension_list(
            crate::formats::lists::DEFAULT_FFMPEG_EXTENSIONS,
        );

        for name in &native {
            assert!(!ffmpeg.contains(name), "{name} is in both video lists");
            assert!(before.contains(name), "{name} is in neither video list");
        }

        for name in &before {
            assert!(
                native.contains(name) || ffmpeg.contains(name),
                "{name} was dropped by the split"
            );
        }

        assert_eq!(
            native.len() + ffmpeg.len(),
            before.len(),
            "every name belongs to exactly one of the two lists"
        );
    }

    /// Sanitized `DEFAULT_VIDEO_EXTENSIONS`, `DEFAULT_FFMPEG_EXTENSIONS` and
    /// `VIDEO_EXTENSIONS_BEFORE_THE_SPLIT` are alphabetical.
    /// WHY: canonical order is what `repair_older_lists` writes and what its `held != canonical`
    /// comparison detects (`src/formats/lists/list_store.rs::repair_older_lists`); entry-set
    /// matching alone is order-insensitive.
    #[test]
    fn the_video_lists_are_written_in_order() {
        for list in [
            crate::formats::lists::DEFAULT_VIDEO_EXTENSIONS,
            crate::formats::lists::DEFAULT_FFMPEG_EXTENSIONS,
            crate::formats::lists::VIDEO_EXTENSIONS_BEFORE_THE_SPLIT,
        ] {
            let entries = crate::formats::text_formats::sanitize_extension_list(list);
            let mut sorted = entries.clone();
            sorted.sort();

            assert_eq!(entries, sorted, "the list is not in alphabetical order");
        }
    }

    /// Pins `[video]` membership: Windows media-engine containers (mp4/mkv/webm/avi/mpg/wmv/
    /// vob) answer true, FFmpeg-only names (flv/ogv/wtv/y4m/dv/hevc) answer false, via
    /// name-only `claims_video_name` on `lists::VIDEO`. Note: only the `[video]` half is
    /// asserted here (`!native(name)`); `[ffmpeg]` membership is covered by the partition test.
    #[test]
    fn the_two_lists_put_each_engine_where_it_belongs() {
        let config = AppConfig::default();
        let native = |name: &str| {
            claims_video_name(
                Path::new(name),
                crate::formats::lists::VIDEO.entries(&config),
            )
        };

        // `ts`/`mts` excluded: shared with `[text] extensions`, so a real file's answer comes
        // from bytes (`looks_like_mpegts`), not from `[video]` membership; no file exists here.
        for name in [
            "film.mp4",
            "clip.mkv",
            "movie.webm",
            "old.avi",
            "clip.mpg",
            "tape.wmv",
            "disc.vob",
        ] {
            assert!(native(name), "{name} is played by the media engine");
        }

        for name in [
            "clip.flv",
            "show.ogv",
            "song.wtv",
            "raw.y4m",
            "capture.dv",
            "film.hevc",
        ] {
            assert!(!native(name), "{name} is played by FFmpeg's player");
        }
    }

    /// Both `matches_any_video_list` and `claims_any_video_name` return true for names in
    /// either list (e.g. `mkv`/`mp4` from `[video]`, `flv`/`y4m` from `[ffmpeg]`), false for
    /// non-video names.
    #[test]
    fn a_name_in_either_list_is_a_video() {
        let config = AppConfig::default();

        for name in ["film.mkv", "clip.mp4", "old.flv", "raw.y4m"] {
            assert!(
                matches_any_video_list(Path::new(name), &config),
                "{name} is a video"
            );
            assert!(
                claims_any_video_name(Path::new(name), &config),
                "{name} is a video by name"
            );
        }

        assert!(!matches_any_video_list(Path::new("notes.txt"), &config));
        assert!(!claims_any_video_name(Path::new("notes.txt"), &config));
    }

    /// For every shipped video name, `matches_any_video_list(path, config)` equals
    /// `matches_any_video_list_in(path, &video, &ffmpeg)`; non-video names are false in both.
    /// Shipped names other than `ts`/`mts` are true (the shared two depend on bytes).
    ///
    /// Pins that cloning the two lists out of `config` changes no answer. Does NOT test lock
    /// ordering in [`is_video_file`] (unobservable from outside) nor slow-volume timing.
    #[test]
    fn both_forms_of_the_question_answer_the_same_for_every_shipped_name() {
        let config = AppConfig::default();
        let video = crate::formats::lists::VIDEO.entries(&config).to_vec();
        let ffmpeg = crate::formats::lists::FFMPEG.entries(&config).to_vec();

        let mut names = video.clone();
        names.extend(ffmpeg.iter().cloned());
        assert!(!names.is_empty(), "this app ships video names");

        // `ts`/`mts` are in `[video]` but skipped by the true-assertion below: no file exists
        // for `clip.ts`/`clip.mts`, so `matches_any_video_list` answers false (no MPEG-TS
        // packets) in both forms. They are covered on disk in
        // `both_forms_settle_the_two_shared_names_by_the_file_behind_them`.
        for name in &names {
            let path = PathBuf::from(format!("clip.{name}"));
            assert_eq!(
                matches_any_video_list(&path, &config),
                matches_any_video_list_in(&path, &video, &ffmpeg),
                "{name} is answered the same by both forms"
            );

            if !TYPESCRIPT_SHARED_EXTENSIONS.contains(&name.as_str()) {
                assert!(
                    matches_any_video_list(&path, &config),
                    "{name} is a name this app ships, and it is a video"
                );
            }
        }

        for name in ["notes.txt", "report.pdf", "archive.zip"] {
            let path = Path::new(name);
            assert!(!matches_any_video_list(path, &config), "{name}");
            assert!(!matches_any_video_list_in(path, &video, &ffmpeg), "{name}");
        }
    }

    /// `ts`/`mts` on disk: an MPEG-TS packet stream answers true and a TypeScript source false,
    /// identically through `matches_any_video_list` and `matches_any_video_list_in`.
    ///
    /// GOTCHA: real files are required — a missing path fails `File::open` -> no packets ->
    /// TypeScript answer, which would let the stream half pass by accident.
    #[test]
    fn both_forms_settle_the_two_shared_names_by_the_file_behind_them() {
        let config = AppConfig::default();
        let video = crate::formats::lists::VIDEO.entries(&config).to_vec();
        let ffmpeg = crate::formats::lists::FFMPEG.entries(&config).to_vec();
        let folder = std::env::temp_dir().join("rust-hover-preview-shared-video-names");
        std::fs::create_dir_all(&folder).expect("a test folder");

        // `MPEGTS_SYNC_RUN` (4) sync bytes one 188-byte packet apart: meets
        // `has_mpegts_packets`, not just a file starting with 0x47.
        let mut stream = vec![0u8; MPEGTS_PACKET_SIZES[0] * MPEGTS_SYNC_RUN];
        for packet in 0..MPEGTS_SYNC_RUN {
            stream[packet * MPEGTS_PACKET_SIZES[0]] = MPEGTS_SYNC_BYTE;
        }
        let source: &[u8] = b"export const answer = 42;\n";

        for extension in ["ts", "mts"] {
            for (name, bytes) in [("stream", stream.as_slice()), ("source", source)] {
                let path = folder.join(format!("{name}.{extension}"));
                std::fs::write(&path, bytes).expect("a test file");

                assert_eq!(
                    matches_any_video_list(&path, &config),
                    matches_any_video_list_in(&path, &video, &ffmpeg),
                    "{name}.{extension} is answered the same by both forms"
                );
                assert_eq!(
                    matches_any_video_list(&path, &config),
                    name == "stream",
                    "{name}.{extension} is {}",
                    if name == "stream" {
                        "the transport stream"
                    } else {
                        "the TypeScript source it shares its name with"
                    }
                );
            }
        }

        let _ = std::fs::remove_dir_all(&folder);
    }
}
