use super::*;

/// `ffprobe` report (`-of default=noprint_wrappers=1`) for an Opus sound with Ogg attached cover
/// art (`METADATA_BLOCK_PICTURE`): the art is a `codec_type=video` stream after the audio one.
/// GOTCHA: `codec_name` precedes `codec_type` per stream; `audio_track_from_report`
/// (`src/ui/preview_window/audio_engine.rs`) holds it until the type line (art `mjpeg` dropped).
const OPUS_WITH_JPEG_ART: &str = "\
codec_name=opus
codec_type=audio
sample_rate=48000
channels=2
bit_rate=N/A
codec_name=mjpeg
codec_type=video
bit_rate=N/A
duration=222.227500
";

/// Same shape with PNG cover art: the second (video) stream names `codec_name=png`; a reader
/// that assigns `codec_name` as lines arrive (last name wins) would name the sound `png`.
const OPUS_WITH_PNG_ART: &str = "\
codec_name=opus
codec_type=audio
sample_rate=48000
channels=2
bit_rate=N/A
codec_name=png
codec_type=video
bit_rate=N/A
duration=358.960000
";

/// Stream `bit_rate=N/A`, container `bit_rate=96000` after `duration=222.227500`: `duration`
/// sets `in_file`, so the later `bit_rate` is `overall` (`sample_rate=48000` is the stream's own).
const OPUS_WITHOUT_A_STREAM_RATE: &str = "\
codec_name=opus
codec_type=audio
sample_rate=48000
channels=2
bit_rate=N/A
duration=222.227500
bit_rate=96000
";

/// Film report: `h264` video stream then `ac3` audio; `audio_track_from_report` drops the
/// video's `codec_name` and adopts `ac3` for the audio stream.
const FILM_WITH_SOUNDTRACK: &str = "\
codec_name=h264
codec_type=video
bit_rate=1200000
codec_name=ac3
codec_type=audio
sample_rate=48000
channels=6
bit_rate=448000
duration=7331.000000
";

/// Opus + attached JPEG art: track carries the audio stream's codec (`Opus`), rate (48 kHz),
/// channels (2) and duration (222.2275 s), not the video stream's.
#[test]
fn a_sound_with_art_inside_it_is_named_by_its_own_codec() {
    let track = audio_track_from_report(OPUS_WITH_JPEG_ART).expect("a track");

    assert_eq!(track.player, audio_track::Player::Ffmpeg);
    assert_eq!(track.codec.as_deref(), Some("Opus"));
    assert_eq!(track.rate, Some(48_000));
    assert_eq!(track.channels, Some(2));
    assert_eq!(track.duration, Some(222.2275));
}

/// Opus + PNG art: same answer (`Opus`, 48 kHz, 2 channels, duration 358.96 s); the video
/// stream's `png` is not the sound's codec.
#[test]
fn a_sound_with_a_png_inside_it_is_named_by_its_own_codec() {
    let track = audio_track_from_report(OPUS_WITH_PNG_ART).expect("a track");

    assert_eq!(track.codec.as_deref(), Some("Opus"));
    assert_eq!(track.rate, Some(48_000));
    assert_eq!(track.channels, Some(2));
    assert_eq!(track.duration, Some(358.96));
}

/// Film: track is the soundtrack (`ac3` -> `Dolby Digital`), not the first `h264` video
/// stream; 48 kHz, 6 channels, 448 kbps stream bitrate, duration 7331.0 s.
#[test]
fn a_film_is_named_by_its_soundtrack_not_its_picture() {
    let track = audio_track_from_report(FILM_WITH_SOUNDTRACK).expect("a track");

    assert_eq!(track.codec.as_deref(), Some("Dolby Digital"));
    assert_eq!(track.rate, Some(48_000));
    assert_eq!(track.channels, Some(6));
    assert_eq!(track.bitrate, Some(448_000));
    assert_eq!(track.duration, Some(7331.0));
}

/// Probe-shaped `Track`: `Player::Native`, `codec`, 44.1 kHz, 2 channels, 128 kbps, `duration`.
fn a_track(codec: &str, duration: f64) -> audio_track::Track {
    audio_track::Track {
        player: audio_track::Player::Native,
        codec: Some(codec.to_string()),
        rate: Some(44_100),
        channels: Some(2),
        bitrate: Some(128_000),
        duration: Some(duration),
    }
}

/// Stream `bit_rate=N/A` -> container average (`bit_rate=96000` after `duration`):
/// `Track::bitrate == Some(96_000)`. `facts_of` (`src/text/audio_preview/card.rs`) emits no
/// bitrate fact when `Track::bitrate` is `None`.
#[test]
fn a_rate_the_container_states_is_read_where_the_stream_states_none() {
    let track = audio_track_from_report(OPUS_WITHOUT_A_STREAM_RATE).expect("a track");

    assert_eq!(
        track.bitrate,
        Some(96_000),
        "the file's own rate is the answer where the stream's is nothing"
    );
}

/// Stream `bit_rate=448000` wins over the container `bit_rate=12000000` after `duration`
/// (`audio_track_from_report`: stream value first, container average fallback).
#[test]
fn a_streams_own_rate_is_drawn_rather_than_the_files_average() {
    let report = "codec_name=ac3\ncodec_type=audio\nsample_rate=48000\nchannels=6\n\
                  bit_rate=448000\nduration=7331.000000\nbit_rate=12000000\n";

    let track = audio_track_from_report(report).expect("a track");

    assert_eq!(track.bitrate, Some(448_000));
}

/// `bitrate: None` + `duration = 20.0`: `with_a_bit_rate`
/// (`src/ui/preview_window/audio_engine.rs`) computes `average_bit_rate` = 320_000 * 8 / 20 =
/// 128_000 bps and `facts_of` draws `128 kbps`. Trailing stated-bitrate case uses
/// `a_track("FLAC", 20.0)` (stated 128 kbps == computed average): the value alone does not
/// prove the early return; only `Some(128_000)` is asserted.
#[test]
fn a_length_the_probe_read_is_enough_for_the_file_average() {
    let folder = std::env::temp_dir().join("rust-hover-preview-audio-bitrate");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("no-rate.flac");
    std::fs::write(&path, vec![0u8; 320_000]).expect("a written file");

    // 320_000 B / 20 s = 128_000 bps average, drawn as `128 kbps`.
    let track = audio_track::Track {
        bitrate: None,
        ..a_track("FLAC", 20.0)
    };
    let filled = with_a_bit_rate(track, &path);

    assert_eq!(
        filled.bitrate,
        Some(128_000),
        "the size over the length the probe stated, in bits a second"
    );

    let facts: Vec<String> = audio_preview::facts_of(&filled, &path)
        .into_iter()
        .map(|fact| fact.text)
        .collect();
    assert!(
        facts.iter().any(|fact| fact == "128 kbps"),
        "a card whose probe states no rate still draws one: {facts:?}"
    );

    // Stated bitrate kept (`with_a_bit_rate` early return); fixture value equals computed average.
    let stated = with_a_bit_rate(a_track("FLAC", 20.0), &path);
    assert_eq!(stated.bitrate, Some(128_000), "the probe's own answer");

    let _ = std::fs::remove_dir_all(&folder);
}

/// `bitrate: None`, `duration: None`: `average_bit_rate` skipped (size alone is no rate);
/// `with_a_bit_rate` falls through to `ffprobe_audio_track` -> `None` for the junk bytes.
/// `facts_of` emits no `bps` fact (`None` is not `0`).
#[test]
fn a_file_with_no_rate_and_no_length_draws_no_rate() {
    let folder = std::env::temp_dir().join("rust-hover-preview-audio-bitrate-none");
    std::fs::create_dir_all(&folder).expect("a test folder");
    let path = folder.join("junk.mp3");
    std::fs::write(&path, b"\0\0\0\x18ftypM4A ").expect("a written file");

    let track = audio_track::Track {
        bitrate: None,
        duration: None,
        ..a_track("MP3", 180.0)
    };
    let filled = with_a_bit_rate(track, &path);

    assert_eq!(
        filled.bitrate, None,
        "a length nothing read leaves the size unusable, and FFmpeg has no sound to answer for"
    );

    let facts: Vec<String> = audio_preview::facts_of(&filled, &path)
        .into_iter()
        .map(|fact| fact.text)
        .collect();
    assert!(
        !facts.iter().any(|fact| fact.contains("bps")),
        "nothing is not zero: {facts:?}"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// Raw ADTS AAC: both engines estimate duration from bit rate (measured drift both ways; a
/// short estimate fills the bar and shows EOF while sound still plays:
/// `src/readers/aac_stream.rs`). `counted_length`
/// (`src/ui/preview_window/audio_engine.rs`) replaces `duration` with `frames * 1024 / rate`
/// (`aac_stream::duration`) only for `codec == Some("AAC")` and a walk-accepted file.
#[test]
fn a_raw_aac_streams_length_is_counted_rather_than_estimated() {
    let folder = std::env::temp_dir().join("rust-hover-preview-aac-counted");
    std::fs::create_dir_all(&folder).expect("a test folder");

    // 3 ADTS frames, rate index 4 (44_100 Hz), payloads 20/300/90: duration = 3 * 1024 /
    // 44_100 s; unequal payloads keep a byte/bitrate estimate from coinciding.
    let mut bytes = Vec::new();
    for payload in [20, 300, 90] {
        bytes.extend(aac_stream::a_frame(4, payload));
    }
    let stream = folder.join("stream.aac");
    std::fs::write(&stream, &bytes).expect("a written file");

    assert_eq!(
        counted_length(a_track("AAC", 999.0), &stream).duration,
        Some(3.0 * 1024.0 / 44_100.0),
        "the length a card is drawn at is the frames the file holds, not the estimate"
    );

    // `codec != "AAC"` returns the track unchanged even though the file beside it is ADTS.
    assert_eq!(
        counted_length(a_track("MP3", 180.0), &stream).duration,
        Some(180.0),
        "the walk is about a raw AAC stream and about nothing else"
    );

    // Non-ADTS bytes (M4A-style box header): `aac_stream::duration` is `None`; probe's 999.0 kept.
    let other = folder.join("not-a-stream.aac");
    std::fs::write(&other, b"\0\0\0\x18ftypM4A \0\0\0\0M4A mp42isom").expect("a written file");

    assert_eq!(
        counted_length(a_track("AAC", 999.0), &other).duration,
        Some(999.0),
        "a file that is not a stream of frames keeps the length its container states"
    );

    let _ = std::fs::remove_dir_all(&folder);
}

/// Ignored end-to-end probe on real files: `probe_audio_track` -> `audio_preview::facts_of`
/// (the track/facts chain a hover runs). Driven by `RHP_AUDIO_FACTS_PROBE`: a readable folder
/// (every directory entry, sorted) or ';'-separated paths; expects Opus files — the sweep flags
/// any file whose first fact is not `"Opus"`. Unset: prints usage and returns (test passes).
/// Run: `$env:RHP_AUDIO_FACTS_PROBE = "<project-root>\sounds";`
/// `cargo test -- --ignored --nocapture audio_facts_probe`.
#[test]
#[ignore = "reads the files named in RHP_AUDIO_FACTS_PROBE"]
fn audio_facts_probe() {
    let Ok(list) = std::env::var("RHP_AUDIO_FACTS_PROBE") else {
        println!("set RHP_AUDIO_FACTS_PROBE to a folder of files, or to one or more paths, separated by ';'");
        return;
    };

    // Readable folder -> every entry path (dirs included), sorted; else ';'-separated paths.
    let entry = std::fs::read_dir(&list).ok();
    let paths: Vec<PathBuf> = match entry {
        Some(files) => {
            let mut paths: Vec<_> = files
                .filter_map(|file| file.ok().map(|file| file.path()))
                .collect();
            paths.sort();
            paths
        }
        None => list
            .split(';')
            .map(str::trim)
            .filter(|path| !path.is_empty())
            .map(PathBuf::from)
            .collect(),
    };

    // Collect misnamed files, assert once at the end (the `println!` above prints each file's
    // facts).
    let mut misnamed: Vec<String> = Vec::new();

    for path in paths {
        let name = path
            .file_name()
            .unwrap_or_default()
            .to_string_lossy()
            .into_owned();
        println!("\n--- {name} ---");

        let Some(track) = probe_audio_track(&path) else {
            panic!("{name}: no probe answers a playable track");
        };

        let facts: Vec<_> = audio_preview::facts_of(&track, &path)
            .into_iter()
            .map(|fact| fact.text)
            .collect();
        println!(
            "player: {:?}, codec: {:?}, facts: {}",
            track.player,
            track.codec,
            facts.join(" · ")
        );

        // `facts_of` puts the format fact first (`Track::codec` or extension); `"Opus"` is
        // hard-coded, so the sweep expects Opus files.
        if facts.first().map(String::as_str) != Some("Opus") {
            misnamed.push(format!("{name}: {:?}", facts.first()));
        }
    }

    assert!(
        misnamed.is_empty(),
        "the format fact names the sound, not its art: {}",
        misnamed.join("; ")
    );
}
