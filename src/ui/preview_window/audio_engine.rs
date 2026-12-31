//! Audio preview backend: file probe, loudness measurement and gain, player choice,
//! end-of-pass rules and the clock for sound cards.

use super::dimensions::audio_font_scale_percent;
use super::*;
use crate::config::config::{DEFAULT_AUDIO_VOLUME, DEFAULT_VIDEO_VOLUME};
use crate::formats::routing::NavCategory;

/// Video preview volume (UNIT: percent 0..=100), read when a player is started so a change
/// reaches the next preview, not one already running.
///
/// CONTRACT: a failed `CONFIG` lock answers `DEFAULT_VIDEO_VOLUME` (= 0, an untouched tray plays
/// films silently on purpose), the setting's own default rather than an arbitrary `0`; `0` is the
/// no-audio launch form (`src/ui/preview_window/video_launch.rs::AudioForm`). A detached window
/// reads its own remembered level (`src/app/detach.rs::detached_volume(false)`).
pub(super) fn current_video_volume() -> u32 {
    if let Some(level) = crate::app::detach::detached_volume(false) {
        return level;
    }
    CONFIG
        .lock()
        .map(|cfg| cfg.video_volume)
        .unwrap_or(DEFAULT_VIDEO_VOLUME)
}

/// Audio preview volume (UNIT: percent 0..=100), read at player start like the video's.
///
/// CONTRACT: a failed `CONFIG` lock answers `DEFAULT_AUDIO_VOLUME` (= 10, quiet but audible; a
/// bare `0` would play the sound silent). A detached window reads its own remembered level
/// (`src/app/detach.rs::detached_volume(true)`).
pub(super) fn current_audio_volume() -> u32 {
    if let Some(level) = crate::app::detach::detached_volume(true) {
        return level;
    }
    CONFIG
        .lock()
        .map(|cfg| cfg.audio_volume)
        .unwrap_or(DEFAULT_AUDIO_VOLUME)
}

/// Start position rule for a hovered sound (`AudioSeek`; default `DEFAULT_AUDIO_SEEK` =
/// `Remember`), read at player start so a change reaches the next hover only.
/// XREF: `src/readers/audio_seek.rs::start_position`.
pub(super) fn current_audio_seek() -> AudioSeek {
    CONFIG
        .lock()
        .map(|cfg| cfg.audio_seek)
        .unwrap_or(DEFAULT_AUDIO_SEEK)
}

/// Top of the beat band in Hz (`BeatHz::top`), or `None` for `Off`; read at paint time so a
/// change reaches a card already on screen on its next draw.
/// XREF: `src/ui/preview_window/audio_meter.rs::output_beat`.
pub(super) fn current_beat_hz() -> Option<u32> {
    CONFIG
        .lock()
        .map(|cfg| cfg.beat_hz)
        .unwrap_or(DEFAULT_BEAT_HZ)
        .top()
}

/// Start position rule for a pinned sound (`Pin Mode Audio Seek`; default
/// `DEFAULT_PIN_MODE_AUDIO_SEEK` = `Start`), read at player start so a change reaches the next
/// pin only.
pub(super) fn current_pin_mode_audio_seek() -> AudioSeek {
    CONFIG
        .lock()
        .map(|cfg| cfg.pin_mode_audio_seek)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_SEEK)
}

/// Whether the clock the sound's card shows is written to the remembered position as the card is
/// repainted (`AudioSeek::Remember` only); pinned reads `Pin Mode Audio Seek`, hovered reads tray
/// `Audio Seek` (same settings as the start positions).
/// XREF: writer `src/ui/preview_window/event_loop.rs` -> `src/readers/audio_seek.rs::remember`.
pub(super) fn position_is_remembered(pinned: bool) -> bool {
    let seek = if pinned {
        current_pin_mode_audio_seek()
    } else {
        current_audio_seek()
    };

    seek == AudioSeek::Remember
}

/// Whether a hovered sound loops (tray `Audio Loop`; default `DEFAULT_AUDIO_LOOP` = true), read
/// at player start so a change reaches the next hover only.
///
/// `false`: the player plays one pass; the hover pass end drops the clock and never restarts
/// (`wrap_audio_player`).
pub(super) fn current_audio_loop() -> bool {
    CONFIG
        .lock()
        .map(|cfg| cfg.audio_loop)
        .unwrap_or(DEFAULT_AUDIO_LOOP)
}

/// What a pinned sound does at the end of a pass (tray `Pin Mode → End of File`; default
/// `DEFAULT_PIN_MODE_AUDIO_END_OF_FILE` = `Loop`), read at player start.
///
/// Mapping: `Pause` -> `PinPassEnd::Held` (stopped, card held at 0:00, next play restarts);
/// `Loop` -> `PinPassEnd::Wrap`; `Continue` -> `PinPassEnd::Walk`
/// (`src/ui/preview_window/pin_walk.rs::ask_pin_walk`, anchor filter and shuffle as Next).
pub(super) fn current_pin_mode_audio_end_of_file() -> PinEndOfFile {
    CONFIG
        .lock()
        .map(|cfg| cfg.pin_mode_audio_end_of_file)
        .unwrap_or(DEFAULT_PIN_MODE_AUDIO_END_OF_FILE)
}

/// Options a sound's card is built with, read from `CONFIG` now.
///
/// `font_scale_percent` = `audio_font_scale_percent(cfg.audio_scale)` inside
/// `src/ui/preview_window/dimensions.rs`: `DEFAULT_TEXT_FONT_SCALE_PERCENT` (125) scaled by
/// `min(share, 1.0) / (DEFAULT_AUDIO_SCALE_PERCENT / 100)` (`share` = `target_scale` or 1.0), so
/// the Audio Scaling share sets the card's room (`audio_box_room`) and font together; tray
/// Text → Font Size never reaches an audio card. Failed lock -> `TextTheme::Light` +
/// `DEFAULT_AUDIO_SCALE`.
pub(super) fn current_audio_options() -> AudioPreviewOptions {
    CONFIG
        .lock()
        .map(|cfg| AudioPreviewOptions {
            theme: cfg.theme,
            font_scale_percent: audio_font_scale_percent(cfg.audio_scale),
            mark_offset_y: cfg.audio_mark_offset_y,
        })
        .unwrap_or(AudioPreviewOptions {
            theme: TextTheme::Light,
            font_scale_percent: audio_font_scale_percent(DEFAULT_AUDIO_SCALE),
            mark_offset_y: crate::config::config::DEFAULT_AUDIO_MARK_OFFSET_Y,
        })
}

/// Theme for a sound card, re-read from `CONFIG` on every repaint (failed lock ->
/// `TextTheme::Light`).
///
/// The theme and mark offset are the card options that still follow the configuration for a
/// drawing already on screen: the Audio Scaling share is fixed to `MediaData::audio_scale`, and
/// repaints/relayouts (`MediaData::refresh_audio_card`, `MediaData::relayout_audio_card`) compose
/// this theme and the current `audio_mark_offset_y` over the frame's share via `audio_options_of`.
pub(super) fn current_audio_theme() -> TextTheme {
    CONFIG
        .lock()
        .map(|cfg| cfg.theme)
        .unwrap_or(TextTheme::Light)
}

/// Card options for a drawing at `scale`: fresh theme (`current_audio_theme`), font percent from
/// `scale` (`audio_font_scale_percent`), and current `audio_mark_offset_y` (failed lock ->
/// `DEFAULT_AUDIO_MARK_OFFSET_Y`).
/// XREF: repaints use `MediaData::audio_scale`, pins `PinnedPreview::audio_scale`.
pub(super) fn audio_options_of(scale: PreviewScale) -> AudioPreviewOptions {
    AudioPreviewOptions {
        theme: current_audio_theme(),
        font_scale_percent: audio_font_scale_percent(scale),
        mark_offset_y: CONFIG
            .lock()
            .map(|cfg| cfg.audio_mark_offset_y)
            .unwrap_or(crate::config::config::DEFAULT_AUDIO_MARK_OFFSET_Y),
    }
}

/// Audio Scaling share (default `DEFAULT_AUDIO_SCALE` = 10%), read when a card is loaded or
/// measured so a change reaches the next hover/pin card, never one already on screen.
/// XREF: `src/ui/preview_window/dimensions.rs::audio_box_room`, `load_audio_card`.
pub(super) fn current_audio_scale() -> PreviewScale {
    CONFIG
        .lock()
        .map(|cfg| cfg.audio_scale)
        .unwrap_or(DEFAULT_AUDIO_SCALE)
}

/// `UNIT: seconds` (10). Cap on the `ffprobe` sound probe (`ffprobe_audio_track`), same value
/// and rationale as `src/ui/preview_window/video_probe.rs::VIDEO_PROBE_TIMEOUT_SECS`: a probe
/// still silent after this is killed (`wait_bounded`) and answers nothing. The in-process
/// `audio_probe` (`src/readers/video_player/frame_copy.rs::audio_probe`) is not bounded here.
pub(super) const AUDIO_PROBE_TIMEOUT_SECS: u64 = 10;

/// `UNIT: Duration` (250 ms, 4 Hz). Repaint cadence for a sound card at rest; while a sound is
/// playing, a marquee moves, or the beat pulse is falling, the loop uses `AUDIO_NAME_REPAINT`
/// (`src/ui/preview_window/event_loop.rs` cadence match).
pub(super) const AUDIO_CARD_REPAINT: Duration = Duration::from_millis(250);

/// `UNIT: Duration` (33 ms, ~30 Hz). Repaint cadence while a name/facts marquee moves, a sound
/// plays, or its beat pulse falls (`src/ui/preview_window/event_loop.rs` cadence match).
/// WHY: `NameScroll::advance` steps `max(1, advance * cadence_ms / NAME_ADVANCE_MS)` px per
/// repaint (`NAME_ADVANCE_MS` = 100, ~10 advances/s, `src/text/audio_preview/card.rs`).
pub(super) const AUDIO_NAME_REPAINT: Duration = Duration::from_millis(33);

/// One-shot force-repaint flag for audio cards and pin chrome: consumers `swap(false, AcqRel)`
/// each tick and repaint at once instead of waiting for `AUDIO_CARD_REPAINT` /
/// `AUDIO_NAME_REPAINT`; writers `store(true, Release)`.
///
/// Set by state a card paint cannot see coming: key hold/release
/// (`src/ui/preview_window/pin_playback.rs::toggle_pinned_audio`), a seek applied by the loop
/// (`src/ui/preview_window/pin_chrome_layout.rs::settle_pinned_audio_seek`), a pass end
/// (`wrap_audio_player`, `end_a_sound_a_pin_took_up`, engine `Held` in `event_loop`), pin
/// restore, volume/popup and hover-state changes.
pub(super) static AUDIO_CARD_DIRTY: AtomicBool = AtomicBool::new(false);

/// Whether `path` is previewed as a sound, for callers with no hover facts of their own
/// (`HoverFacts::read(path).is_audio()`; see
/// `src/ui/preview_window/hover_facts.rs::HoverFacts::is_audio`).
pub(super) fn drawn_as_audio(path: &Path) -> bool {
    HoverFacts::read(path).is_audio()
}

/// Card model for a sound at the given clock and marquee offsets, or `None` when
/// `audio_track::probed(path)` holds no `Track` (`Probed::NotAsked`: unprobed or nothing
/// playable).
///
/// `name_offset` / `facts_offset`: marquee scroll in px (`0` for hover measure and first frame;
/// repaints pass `NameScroll::offset`; `src/text/audio_preview/card.rs::NameScroll`).
/// `chrome`: pin controls; `None` for a hover card whose window takes no clicks
/// (`src/text/audio_preview/card.rs::Card::controls`).
/// GOTCHA: `chrome` is passed in (`pinned_audio_chrome`) because `refresh_audio_card` and
/// `relayout_audio_card` run with `CURRENT_MEDIA` held; taking the pin lock under it inverts the
/// order used elsewhere (pin lock -> `CURRENT_MEDIA`, e.g. `toggle_pinned_playback`).
pub(super) fn audio_card(
    path: &Path,
    elapsed: Option<f64>,
    duration: Option<f64>,
    name_offset: i32,
    facts_offset: i32,
    chrome: Option<CardChrome>,
) -> Option<Card> {
    let Probed::Track(track) = audio_track::probed(path) else {
        return None;
    };

    Some(Card {
        name: audio_preview::name_of(path),
        facts: audio_preview::facts_of(&track, path),
        duration: duration.or(track.duration),
        elapsed,
        name_offset,
        facts_offset,
        beat: 0.0,
        controls: chrome,
    })
}

/// Marquee scroll for a sound's facts line (`src/text/audio_preview/card.rs::facts_scroll`), or
/// `None` when `audio_card` finds no track; measured against the room the clock leaves.
///
/// Asked at card put-up: hover preview arrival (`event_loop`) and a file swapped into a pin
/// (`src/ui/preview_window/pin_install.rs::install_pinned_media`), so the scroll starts with the
/// card.
pub(super) fn audio_facts_marquee(
    path: &Path,
    elapsed: Option<f64>,
    duration: Option<f64>,
    width: u32,
    dpi: u32,
) -> Option<audio_preview::NameScroll> {
    let card = audio_card(path, elapsed, duration, 0, 0, None)?;

    Some(audio_preview::facts_scroll(
        &card,
        width,
        dpi,
        current_audio_options(),
    ))
}

/// Facts-line row in card pixels (a pointer resting on it engages/releases the marquee;
/// `src/text/audio_preview/card.rs::NameScroll::set_engaged`), or `None` with no track.
/// XREF: stored by `src/ui/preview_window/pin_lifecycle.rs::note_audio_facts_rect`.
pub(super) fn audio_facts_rect(
    path: &Path,
    elapsed: Option<f64>,
    duration: Option<f64>,
    width: u32,
    dpi: u32,
) -> Option<RECT> {
    let card = audio_card(path, elapsed, duration, 0, 0, None)?;

    audio_preview::facts_rect(&card, width, dpi, current_audio_options())
}

/// Build the painted card for a hovered sound into the layout's box; stores
/// `audio_scale: Some(current_audio_scale())` so repaints/relayouts keep this font share (see
/// `MediaData::audio_scale`).
pub(super) fn load_audio_card(path: &Path, width: u32, height: u32, dpi: u32) -> Option<MediaData> {
    // No controls: hover card (its window takes no clicks — see `audio_card`).
    let card = audio_card(path, None, None, 0, 0, None)?;
    // The frame's own share from here on: repaints/relayouts paint with
    // `audio_options_of(scale)` from `MediaData::audio_scale` (font pinned, theme/mark offset
    // re-read), so an Audio Scaling change reaches the next hover/pin only. A pin taken up over
    // this hover reads the same `MediaData::audio_scale`
    // (`src/ui/preview_window/pin_install.rs::take_up_pinned_window`).
    let scale = current_audio_scale();
    let (pixels, width, height) =
        audio_preview::render(&card, width, height, dpi, audio_options_of(scale))?;

    Some(MediaData {
        frames: vec![Arc::new(ImageFrame::new(pixels, width, height, 0))],
        shared_frames: None,
        all_frames_loaded: None,
        known_total_frames: None,
        current_frame: 0,
        last_frame_time: Instant::now(),
        media_type: MediaType::Audio,
        stream_cancel: None,
        video_process: None,
        loading_start: None,
        text_state: None,
        audio_scale: Some(scale),
        animation: AnimationPlayback::default(),
        paused: false,
        shown_for_the_hand: None,
    })
}

/// Full probe for a sound: `probe_audio_track_briefly` (engine `audio_probe` first, then
/// `ffprobe_audio_track`), `counted_length` (raw AAC), then `measure_audio_gain` when a track
/// came back.
///
/// CONTRACT: `None` when neither probe answers (no preview). Runs on the caller's thread (via
/// `audio_track::ask` from the hover probe, never the tick); the loudness measure is one full
/// decode done here for later hovers
/// (`src/shell/tray/commands/toggles.rs::toggle_normalize_volume`).
pub(super) fn probe_audio_track(path: &Path) -> Option<audio_track::Track> {
    let track = probe_audio_track_briefly(path);

    let track = track.map(|track| counted_length(track, path));

    if track.is_some() {
        measure_audio_gain(path);
    }

    track
}

/// Probe without playing-only work: same two probes as `probe_audio_track` plus
/// `with_a_bit_rate`, without `counted_length` (file walk) or the loudness measure.
///
/// Playlist sweep probe (`src/ui/preview_window/pin_playlist.rs::start_the_prober`): a folder of
/// files must not pay a full decode per row.
pub(super) fn probe_audio_track_briefly(path: &Path) -> Option<audio_track::Track> {
    video_player::audio_probe(path)
        .or_else(|| ffprobe_audio_track(path))
        .map(|track| with_a_bit_rate(track, path))
}

/// Fill `Track::bitrate` when the probe left it out (without it the card omits its kbps fact;
/// `src/text/audio_preview/card.rs::facts_of`).
///
/// ORDER: keep a stated bitrate; else file size over `duration` (`average_bit_rate`); else
/// `ffprobe_audio_track(...).bitrate` (container average). Through `audio_track::ask`
/// (`src/readers/audio_track.rs::ask`) the whole probe, including that ffprobe pass, is memoized
/// per file version.
pub(super) fn with_a_bit_rate(track: audio_track::Track, path: &Path) -> audio_track::Track {
    if track.bitrate.is_some() {
        return track;
    }

    let bitrate = track
        .duration
        .and_then(|duration| average_bit_rate(path, duration))
        .or_else(|| ffprobe_audio_track(path).and_then(|probed| probed.bitrate));

    match bitrate {
        Some(bitrate) => audio_track::Track {
            bitrate: Some(bitrate),
            ..track
        },
        None => track,
    }
}

/// Average bitrate of a file: `bytes * 8 / duration` rounded; UNIT bits per second (the unit of
/// `Track::bitrate`, drawn by `src/text/audio_preview/card.rs::bitrate_label`).
///
/// `None` when metadata fails, `duration <= 0.0`, the rounded rate exceeds `u32::MAX`, or it
/// rounds to `0`.
fn average_bit_rate(path: &Path, duration: f64) -> Option<u32> {
    let bytes = std::fs::metadata(path).ok()?.len();
    let bitrate = (bytes as f64 * 8.0 / duration).round();

    (duration > 0.0 && bitrate <= u32::MAX as f64)
        .then_some(bitrate as u32)
        .filter(|bitrate| *bitrate > 0)
}

/// Replace a probe's duration with the frame-counted length for raw ADTS AAC
/// (`src/readers/aac_stream.rs::duration`); other codecs and files the walk rejects (e.g.
/// `.m4a`) are returned unchanged.
///
/// WHY: both engines estimate a raw stream's length from bitrate; a short estimate fills the bar
/// and shows EOF while sound is still playing (`audio_clock`).
/// Test: `src/ui/preview_window/tests/pin_audio_facts.rs::a_raw_aac_streams_length_is_counted_rather_than_estimated`.
pub(super) fn counted_length(track: audio_track::Track, path: &Path) -> audio_track::Track {
    if track.codec.as_deref() != Some("AAC") {
        return track;
    }

    match aac_stream::duration(path) {
        Some(duration) => audio_track::Track {
            duration: Some(duration),
            ..track
        },
        None => track,
    }
}

/// Probe a file with `ffprobe.exe` (`src/formats/codecs.rs::ffprobe_available`), reading container
/// streams rather than playing; `Some(Track { player: Player::Ffmpeg, .. })` for any report with
/// an audio stream, `None` when ffprobe is unavailable/fails/times out or holds no audio.
pub(super) fn ffprobe_audio_track(path: &Path) -> Option<audio_track::Track> {
    // ffprobe's own presence, not the player's: the card's facts come from ffprobe, and a build
    // can ship ffprobe without ffplay (`src/formats/codecs.rs::ffprobe_available` WHY: gating on
    // the player dropped FLAC card facts on such machines).
    if !codecs::ffprobe_available() {
        return None;
    }

    // Spawned so `src/app/engine_processes.rs::adopt` puts it in the job before any wait, then
    // waited under `AUDIO_PROBE_TIMEOUT_SECS`
    // (`src/ui/preview_window/video_probe.rs::wait_bounded` kills at the deadline).
    let program = codecs::ffprobe_program()?;
    let child = engine_processes::hidden_command(program)
        .args([
            "-v",
            "error",
            "-err_detect",
            "ignore_err",
            "-fflags",
            "+genpts+discardcorrupt+igndts",
            "-show_entries",
            // Container average, fallback for a stream that states no rate: ffprobe writes
            // format entries after all streams, `duration` first (`audio_track_from_report`).
            "format=duration,bit_rate:stream=codec_type,codec_name,sample_rate,channels,bit_rate",
            "-of",
            "default=noprint_wrappers=1",
        ])
        .arg(path)
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .ok()?;

    engine_processes::adopt(child.id());

    let output = wait_bounded(child, Duration::from_secs(AUDIO_PROBE_TIMEOUT_SECS))?;
    let report = String::from_utf8_lossy(&output.stdout);

    audio_track_from_report(&report)
}

/// Parse an `ffprobe` report (`-of default=noprint_wrappers=1`) into `Track { player: Ffmpeg }`,
/// or `None` when no `codec_type=audio` stream appears.
///
/// GOTCHA: fields arrive stream by stream with `codec_name` before `codec_type`; the name is held
/// until the type line, adopted for an audio stream and dropped for a picture (cover art).
/// Stream fields are read only while `in_audio`; `in_file` starts at the `duration` line, after
/// all streams, after which `bit_rate` is the container average.
pub(super) fn audio_track_from_report(report: &str) -> Option<audio_track::Track> {
    let mut in_audio = false;
    let mut heard_audio = false;
    let mut codec: Option<String> = None;
    let mut held_codec: Option<String> = None;
    let mut rate: Option<u32> = None;
    let mut channels: Option<u16> = None;
    let mut bitrate: Option<u32> = None;
    let mut overall: Option<u32> = None;
    let mut duration: Option<f64> = None;
    // Format entries (`duration`, then format `bit_rate`) come after all streams: a `bit_rate`
    // read past this is the container average, not a stream's.
    let mut in_file = false;

    for line in report.lines() {
        let Some((key, value)) = line.split_once('=') else {
            continue;
        };
        let value = value.trim();

        match key.trim() {
            "codec_type" => {
                in_audio = value == "audio";
                heard_audio |= in_audio;
                // `codec_name` arrived before `codec_type`: adopt it for an audio stream, forget
                // it for a picture.
                if in_audio {
                    codec = held_codec.take();
                } else {
                    held_codec = None;
                }
            }
            "codec_name" => held_codec = Some(codec_label(value)),
            "sample_rate" if in_audio => rate = value.parse().ok(),
            "channels" if in_audio => channels = value.parse().ok(),
            "bit_rate" if in_audio && !in_file => bitrate = value.parse().ok(),
            "bit_rate" if in_file => overall = value.parse().ok(),
            "duration" => {
                duration = value.parse().ok();
                in_file = true;
            }
            _ => {}
        }
    }

    heard_audio.then_some(audio_track::Track {
        player: Player::Ffmpeg,
        codec,
        rate: rate.filter(|rate| *rate > 0),
        channels: channels.filter(|channels| *channels > 0),
        // Stream bitrate preferred; container average as fallback.
        bitrate: bitrate.or(overall).filter(|bitrate| *bitrate > 0),
        duration: duration.filter(|duration| *duration > 0.0),
    })
}

/// Friendly label for an FFmpeg codec name (`Track::codec`): known names mapped (as in
/// `src/readers/video_player/frame_copy.rs::codec_name`), `pcm_*` -> `PCM`, else upper-cased.
pub(super) fn codec_label(name: &str) -> String {
    match name {
        "mp3" => "MP3",
        "flac" => "FLAC",
        "alac" => "ALAC",
        "aac" => "AAC",
        "opus" => "Opus",
        "vorbis" => "Vorbis",
        "speex" => "Speex",
        "wmav1" | "wmav2" | "wmapro" => "WMA",
        "wmalossless" => "WMA Lossless",
        "ac3" => "Dolby Digital",
        "eac3" => "Dolby Digital Plus",
        "dts" => "DTS",
        "ape" => "Monkey's Audio",
        "wavpack" => "WavPack",
        "tta" => "True Audio",
        "musepack" | "mpc7" | "mpc8" => "Musepack",
        "shorten" => "Shorten",
        "tak" => "TAK",
        "amrnb" => "AMR",
        "amrwb" => "AMR-WB",
        "cook" | "atrac3" | "atrac3p" | "sipr" => "RealAudio",
        "dsd_lsbf" | "dsd_msbf" | "dsd_lsbf_planar" | "dsd_msbf_planar" => "DSD",
        name if name.starts_with("pcm_") => "PCM",
        name => return name.to_uppercase(),
    }
    .to_string()
}

/// `UNIT: seconds` (15). Cap on the loudness decode (`measure_audio_loudness`), longer than
/// `AUDIO_PROBE_TIMEOUT_SECS` because it decodes every sample, not a header. A timeout answers
/// `None`, stored as gain `1.0` (`finish_gain_scan`): played as it holds.
pub(super) const AUDIO_GAIN_TIMEOUT_SECS: u64 = 15;

/// Paths whose loudness is being measured right now; dedupes concurrent scans of one file
/// (`begin_gain_scan` / `end_gain_scan`). A poisoned lock admits and releases nothing.
pub(super) static MEASURING_GAIN: Lazy<Mutex<Vec<PathBuf>>> = Lazy::new(|| Mutex::new(Vec::new()));

/// Bound on `MEASURING_GAIN`: at this length the whole list is cleared (same bound and reasoning
/// as `src/ui/preview_window/hover_facts.rs::MEASURING_MAX_ENTRIES`); clearing can drop in-flight
/// entries, at worst re-admitting a duplicate scan.
pub(super) const MEASURING_GAIN_MAX_ENTRIES: usize = 64;

/// Whether a sound's loudness is measured and applied: `config.normalize_volume` (default
/// `DEFAULT_NORMALIZE_VOLUME` = false) AND `codecs::normalize_available` (`ffmpeg.exe` for
/// `ebur128` and `ffplay.exe` for the gain filter).
pub(super) fn normalizing_audio() -> bool {
    let wanted = CONFIG
        .lock()
        .map(|config| config.normalize_volume)
        .unwrap_or(DEFAULT_NORMALIZE_VOLUME);

    normalize_available_for(wanted)
}

/// Same for a video's soundtrack: `config.normalize_video_volume` (default
/// `DEFAULT_NORMALIZE_VIDEO_VOLUME` = false) AND `codecs::normalize_available`.
/// XREF: `src/shell/tray/commands/toggles.rs::toggle_normalize_video_volume`.
pub(super) fn normalizing_video() -> bool {
    let wanted = CONFIG
        .lock()
        .map(|config| config.normalize_video_volume)
        .unwrap_or(DEFAULT_NORMALIZE_VIDEO_VOLUME);

    normalize_available_for(wanted)
}

/// `wanted && codecs::normalize_available()`: the half both gates above share.
pub(super) fn normalize_available_for(wanted: bool) -> bool {
    wanted && codecs::normalize_available()
}

/// Claim `path` in `MEASURING_GAIN`; `false` when already running or the lock is poisoned.
/// CONTRACT: a `true` answer must be paired with `end_gain_scan` (done by `finish_gain_scan`).
/// GOTCHA: at `MEASURING_GAIN_MAX_ENTRIES` the list is cleared, so other in-flight scans lose
/// their claim and may be re-admitted.
pub(super) fn begin_gain_scan(path: &Path) -> bool {
    let Ok(mut measuring) = MEASURING_GAIN.lock() else {
        return false;
    };

    if measuring.iter().any(|running| running == path) {
        return false;
    }

    if measuring.len() >= MEASURING_GAIN_MAX_ENTRIES {
        measuring.clear();
    }

    measuring.push(path.to_path_buf());

    true
}

/// Release `path` from `MEASURING_GAIN`; no-op on a poisoned lock (entry stays).
pub(super) fn end_gain_scan(path: &Path) {
    let Ok(mut measuring) = MEASURING_GAIN.lock() else {
        return;
    };

    measuring.retain(|running| running != path);
}

/// Measure a sound's loudness on the calling thread when `normalizing_audio()` and no gain is
/// memoized (`measure_gain`); called from `probe_audio_track` on the hover-waiting probe thread,
/// never the preview tick.
pub(super) fn measure_audio_gain(path: &Path) {
    measure_gain(path, normalizing_audio());
}

/// Shared measurement body: no-op when `!wanted` or `audio_track::gain(path)` is already `Some`
/// (`Some(1.0)` is a stored result too); one active scan per path via `begin_gain_scan`.
pub(super) fn measure_gain(path: &Path, wanted: bool) {
    if !wanted || audio_track::gain(path).is_some() {
        return;
    }

    if begin_gain_scan(path) {
        finish_gain_scan(path);
    }
}

/// Measure off-thread when no gain is memoized yet and no scan is already running.
///
/// For a sound playing unmeasured (Normalize enabled after it was probed, or FFmpeg added later):
/// nothing waits on it; the current pass plays as the file holds and the gain is used from the
/// next start (`start_audio_playback_at` calls this on `gain == None`). Also used for video
/// soundtracks (`src/ui/preview_window/video_playback.rs`).
pub(super) fn spawn_gain_scan(path: &Path) {
    if audio_track::gain(path).is_some() || !begin_gain_scan(path) {
        return;
    }

    let path = path.to_path_buf();

    std::thread::spawn(move || finish_gain_scan(&path));
}

/// Measure and store the gain (`audio_track::remember_gain`), always releasing the
/// `MEASURING_GAIN` claim (`end_gain_scan`).
///
/// CONTRACT: a failed/silent/timed-out measurement is stored as `1.0` (`unwrap_or(1.0)`), not
/// left unmeasured — the file plays as it holds and is not re-measured on later hovers. A stored
/// `Some(1.0)` still routes to the FFmpeg filter (`audio_track::gain`).
pub(super) fn finish_gain_scan(path: &Path) {
    let gain = measure_audio_loudness(path).unwrap_or(1.0);

    audio_track::remember_gain(path, gain);
    end_gain_scan(path);
}

/// Target integrated loudness for `Normalize`, `UNIT: LUFS` (ITU-R BS.1770), `-14.0`.
///
/// WHY -14: streaming services normalize to it, and the target is an app property so equal
/// loudness gives equal gain whatever the peaks. Rejected: peak-normalizing to full scale made
/// two files at `-13.3 LUFS` with peaks at `0` and `-2 dBFS` come out 2 dB apart
/// (`src/ui/preview_window/tests/pin_keys.rs::a_files_loudness_and_not_its_peak_is_what_normalize_measures`).
/// A file already at target measures as gain `1.0`, an answer distinct from unmeasured `None`
/// (`audio_track::gain`).
pub(super) const NORMALIZE_TARGET_LUFS: f64 = -14.0;

/// True-peak ceiling for any gain that lifts a file, `UNIT: dBTP` (`-1.0`).
///
/// WHY: loudness is an average and peak is worst case; lifting a limited master to the target
/// would clip samples already at `0 dBFS`. Formula (`audio_gain_from_report`):
/// `ceiling = 10^((ceiling_dbfs - peak) / 20)`, `gain = wanted.min(ceiling.max(1.0))`.
/// CONTRACT: the ceiling never binds on a reduction (`ceiling.max(1.0)`): a loud file is still
/// brought down to target even when its peaks exceed the ceiling.
pub(super) const NORMALIZE_PEAK_CEILING_DBFS: f64 = -1.0;

/// Measure a sound's gain against `NORMALIZE_TARGET_LUFS` / `NORMALIZE_PEAK_CEILING_DBFS` with
/// FFmpeg's `ebur128` filter (`-map 0:a:0` only, output discarded via `-f null -`), or `None`
/// when FFmpeg is unavailable/fails/times out.
///
/// Reads the `Summary` block: `I:` integrated loudness (LUFS), `Peak:` true peak (dBFS, asked
/// for by `peak=true`). `framelog=quiet` suppresses the per-frame lines, leaving a summary-sized
/// report instead of thousands of lines.
/// WHY `ebur128` over `loudnorm`: `loudnorm` runs a full dynamic normalization pass per
/// measurement (several times the decode cost) for numbers this discards.
pub(super) fn measure_audio_loudness(path: &Path) -> Option<f64> {
    if !codecs::normalize_available() {
        return None;
    }

    // Adopted by the job and waited under `AUDIO_GAIN_TIMEOUT_SECS`; `wait_bounded` kills at the
    // deadline (same arrangement as `ffprobe_audio_track`).
    let program = codecs::ffmpeg_program()?;
    let child = engine_processes::hidden_command(program)
        .args(["-v", "info", "-nostdin", "-hide_banner"])
        .arg("-i")
        .arg(path)
        .args(["-map", "0:a:0", "-af", "ebur128=peak=true:framelog=quiet"])
        .args(["-f", "null", "-"])
        .stdout(Stdio::null())
        .stderr(Stdio::piped())
        .spawn()
        .ok()?;

    engine_processes::adopt(child.id());

    let output = wait_bounded(child, Duration::from_secs(AUDIO_GAIN_TIMEOUT_SECS))?;
    let report = String::from_utf8_lossy(&output.stderr);

    audio_gain_from_report(&report)
}

/// Gain asked for by an `ebur128` report: `10^((target - I) / 20)` clamped so the true peak
/// stays at `NORMALIZE_PEAK_CEILING_DBFS` (`gain = wanted.min(ceiling.max(1.0))`), or `None`
/// when no finite `Summary:` `I:` / `Peak:` pair parses.
///
/// GOTCHA: parse the `Summary:` block — per-frame lines repeat `I:` and `TPK:` with momentary
/// values. Non-finite values (silence reports `Peak: -inf`) return `None`, as does a gain that is
/// not finite or not positive.
pub(super) fn audio_gain_from_report(report: &str) -> Option<f64> {
    let summary = report.split_once("Summary:")?.1;

    let integrated = read_ebur128(summary, "I:")?;
    let peak = read_ebur128(summary, "Peak:")?;

    if !integrated.is_finite() || !peak.is_finite() {
        return None;
    }

    let wanted = 10f64.powf((NORMALIZE_TARGET_LUFS - integrated) / 20.0);
    // Headroom clamp; `max(1.0)` floor so a reduction (gain <= 1.0) is never blocked by the
    // ceiling.
    let ceiling = 10f64.powf((NORMALIZE_PEAK_CEILING_DBFS - peak) / 20.0);

    let gain = wanted.min(ceiling.max(1.0));

    (gain.is_finite() && gain > 0.0).then_some(gain)
}

/// First whitespace-separated number after `field` on the first line of `summary` containing it;
/// parsed by whitespace because the value column width moves with the number.
pub(super) fn read_ebur128(summary: &str, field: &str) -> Option<f64> {
    summary
        .lines()
        .find_map(|line| line.split_once(field))
        .and_then(|(_, value)| value.split_whitespace().next())
        .and_then(|value| value.parse::<f64>().ok())
}

/// Which player actually plays `path` now: `player_for_gain(track.player, normalizing_audio(),
/// audio_track::gain(path))`. A measured gain forces FFmpeg (the Windows media engine cannot
/// take an `-af` filter), so a file probed `Native` may still be playing in ffplay.
///
/// CONTRACT: every runtime question about a playing sound (pause, seek, clock) uses this, never
/// `track.player`.
pub(super) fn playing_player(path: &Path, track: &audio_track::Track) -> Player {
    player_for_gain(track.player, normalizing_audio(), audio_track::gain(path))
}

/// Pure rule behind `playing_player`: `Player::Ffmpeg` when `normalizing && gain.is_some()`,
/// else `probed`. `Some(1.0)` is a measured gain (a filter like any other), not `None`.
/// Test: `src/ui/preview_window/tests/pin_keys.rs::a_gain_puts_a_probed_native_sound_on_ffmpegs_player`.
pub(super) fn player_for_gain(probed: Player, normalizing: bool, gain: Option<f64>) -> Player {
    if normalizing && gain.is_some() {
        return Player::Ffmpeg;
    }

    probed
}

/// Whether a pinned sound is held (paused): the one answer both a press
/// (`src/ui/preview_window/pin_playback.rs::toggle_pinned_audio`) and the play glyph
/// (`src/ui/preview_window/pin_lifecycle.rs::pinned_audio_chrome`) read.
///
/// Native: the engine's own paused state (`engine_paused` from `video_player::is_paused`), never
/// `is_playing` — a held engine session still exists, so `is_playing` is true for a paused sound.
/// FFmpeg: this app ended the player and kept the held second in `paused` (`audio_clock`).
/// Plain args rather than a path so the rule is testable without the preview thread's
/// thread-local session (same shape as
/// `src/readers/video_player/playback.rs::a_sound_that_has_played_to_its_end`).
pub(super) fn a_sound_that_is_held(
    paused: Option<f64>,
    player: Player,
    engine_paused: bool,
) -> bool {
    paused.is_some() || (player == Player::Native && engine_paused)
}

/// Start the player a sound's card is drawn against; `true` means a player came up.
///
/// CONTRACT: `false` when `audio_track::playable` is `None` or the chosen player failed to start;
/// `true` means the caller can arm a clock (`media.video_process.is_some()` for FFmpeg,
/// `video_player::is_playing()` for the engine). Volume 0 still starts a player: silence is a
/// level, not the absence of playback (see `start_audio_playback_at`).
///
/// `start` is seconds into the file, computed by the caller
/// (`src/readers/audio_seek.rs::start_position` from file length and `Volume → Audio Seek` at the
/// hover; `0.0` for a wrap pass in `wrap_audio_player`).
///
/// Player choice: `normalizing_audio()` (tray `Normalize` on and `codecs::normalize_available()`)
/// with `audio_track::gain(path)` = `Some` forces FFmpeg (`-af` filter; the Windows media engine
/// cannot take a filter); every other file uses the engine its probe chose (`playing_player`).
pub(super) fn start_audio_playback(path: &Path, media: &mut MediaData, start: f64) -> bool {
    start_audio_playback_at(path, media, start, current_audio_volume())
}

/// Same as `start_audio_playback` at a caller-named `volume` (percent 0..=100), applied to the
/// player's session/mixer, never as an FFmpeg filter.
///
/// WHY `volume`: a pin's player starts at that window's own level (`PinVolume` in
/// `src/ui/preview_window/pin_chrome_layout.rs`, a knob moved on the pin) rather than
/// `current_audio_volume()` (the tray setting a hover reads). One function keeps one answer to
/// which player starts a file.
pub(super) fn start_audio_playback_at(
    path: &Path,
    media: &mut MediaData,
    start: f64,
    volume: u32,
) -> bool {
    let Some(track) = audio_track::playable(path) else {
        return false;
    };

    // A fresh start rebuilds the player under the current loop rule, superseding any pass-end debt
    // owed from a pin take-up (see `owe_a_pass_end`).
    drop_the_owed_pass_end();

    // ORDER: sweep the previous preview's FFmpeg player (`VIDEO_PID`) before starting another so
    // two sounds never overlap; same sweep as the video path
    // (`src/ui/preview_window/pin_install.rs::swap_pinned_media`). The engine session is stopped by
    // `video_player::play_audio` itself; this covers the FFmpeg player whose `Child` handle was
    // dropped with its hover before the process was confirmed gone.
    kill_stray_video_process();

    // INVARIANT: volume 0 still starts a player and keeps the sound seekable; zero means silence,
    // not "no audio". Engine: `SetMuted(true)` in
    // `src/readers/video_player/session.rs::Session::begin`. FFmpeg: mixer session at 0.0 via
    // `src/ui/preview_window/audio_session.rs::ask_the_mixer` (never a mute).
    if normalizing_audio() {
        match audio_track::gain(path) {
            // `Some(1.0)` is a measured gain, not "no gain": target-standing files and
            // failed/silent measurements are stored as 1.0 (`finish_gain_scan`) and still take the
            // FFmpeg filter.
            Some(gain) => {
                // ORDER: stop the engine session before handing the file to FFmpeg so a natively
                // playing sound (started before its gain was measured) does not overlap the
                // filtered player (`src/readers/video_player/playback.rs::stop`).
                video_player::stop();

                media.video_process =
                    start_audio_player(path, volume, start, Some(gain), pin_audio_loops());

                return media.video_process.is_some();
            }
            // Unmeasured (`gain` `None`): play this hover as the file holds, and measure on a side
            // thread for the next hover — decoding every sample is never inline work for the tick
            // (see `spawn_gain_scan`).
            None => spawn_gain_scan(path),
        }
    }

    // Effective player (probe + normalization gain): same answer `playing_player` gives while the
    // sound is up.
    match playing_player(path, &track) {
        Player::Native => {
            // Fast path: same file already playing on the engine returns `true` without restarting,
            // re-seeking or touching volume; `pin_install.rs::swap_pinned_media` relies on it to
            // keep the session, then applies its own `video_player::seek(start)`.
            if video_player::playing_path().as_deref() == Some(path) && video_player::is_playing() {
                return true;
            }

            // `loop_` = `pin_audio_loops()`: hover uses `audio_loop`; pinned uses
            // `pin_mode_audio_end_of_file == Loop`, else the engine plays once and `audio_ended`
            // reports the pass end (`pinned_native_audio_end`).
            video_player::play_audio(path, volume, start, pin_audio_loops());
            video_player::is_playing()
        }
        Player::Ffmpeg => {
            // Starts with no gain filter: the `Some(gain)` arm above returned whenever
            // `normalizing_audio() && gain.is_some()`; reaching here means the probe chose FFmpeg
            // or normalization is off/unavailable (`playing_player`).
            media.video_process = start_audio_player(path, volume, start, None, pin_audio_loops());
            media.video_process.is_some()
        }
    }
}

/// Whether the player takes the whole file round itself (`ffplay -loop 0`) instead of one pass
/// whose exit this side wraps (`wrap_audio_player`).
///
/// Formula: `loop_ && !(start.is_finite() && start > 0.0)` — `start` in seconds; a finite
/// `start > 0.0` gets `-ss` and no `-loop` (`start_audio_player`).
/// GOTCHA: `ffplay -loop` loops back to the `-ss` start position, so looping a mid-file start
/// would replay only the tail. Mid-file starts play once and exit; `wrap_audio_player` restarts
/// them at 0:00 with the loop.
///
/// Clock (`audio_clock`): a self-looping player never exits, so no pass end exists; elapsed time
/// wraps modulo duration instead of clamping at the end.
pub(super) fn player_loops_itself(loop_: bool, start: f64) -> bool {
    loop_ && !(start.is_finite() && start > 0.0)
}

/// Whether `player` actually loops itself under `loop_` when begun at `from` seconds.
///
/// `Player::Ffmpeg`: `player_loops_itself(loop_, from)` — `ffplay -loop` returns to the `-ss`
/// start, so a mid-file start is never given `-loop` (`start_audio_player`).
/// `Player::Native`: plain `loop_` — `Session::begin` calls `engine.SetLoop(loop_)`, which loops
/// the whole source wherever playback was seeked to. Using the FFmpeg rule for the engine was the
/// bug: a pinned sound taken up at a remembered position under `End of File = Jump/Pause` kept a
/// self-looping engine that never reported `ENDED`, so the jump was unreachable until a manual
/// step began a fresh pinned player (`take_up_pinned_audio`).
pub(super) fn a_player_loops_itself(player: Player, loop_: bool, from: f64) -> bool {
    match player {
        Player::Native => loop_,
        Player::Ffmpeg => player_loops_itself(loop_, from),
    }
}

/// FFmpeg `-af` filter for a sound's measured gain: `volume=<gain:.4>`, or `None` when unmeasured.
///
/// CONTRACT: gain only, never the app's level (that goes to the mixer session,
/// `src/ui/preview_window/audio_session.rs::ask_the_mixer`). A gain of 1.0 still yields a filter
/// (`volume=1.0000`): it is the stored answer for a file already at target and for failed/silent
/// measurements (`finish_gain_scan`; see `audio_track::gain`).
pub(super) fn audio_gain_filter(gain: Option<f64>) -> Option<String> {
    gain.map(|gain| format!("volume={gain:.4}"))
}

/// Start FFmpeg's (`ffplay`) player on a sound with no window: `-nodisp -autoexit -loglevel quiet`.
///
/// Arg order: `-af` from `audio_gain_filter(gain)` only; then `-ss <start:.3>` or `-loop 0`; then
/// the path as the input.
/// - `-af`: measured gain only, never the app's level (mixer session after spawn,
///   `audio_session::ask_the_mixer`).
/// - `start` finite and `> 0.0`: `-ss` seeks the input before decode; no `-loop`, so the pass
///   plays once and exits at EOF (`-autoexit`).
/// - else `player_loops_itself(loop_, start)` (`loop_` from `pin_audio_loops()`): `-loop 0` loops
///   the whole file from 0:00.
/// - A non-looping pass exit is answered by `wrap_audio_player` (restart at 0:00, pin walk, hold).
///
/// Child bookkeeping: recorded as `Kind::Player` (`engine_processes::record_player`), noted in
/// `VIDEO_PID` with `FFPLAY_IMAGE_NAME` (`note_player_process`), `VIDEO_HWND` cleared (no window),
/// and given its level via the mixer session.
pub(super) fn start_audio_player(
    path: &Path,
    volume: u32,
    start: f64,
    gain: Option<f64>,
    loop_: bool,
) -> Option<PlayerProcess> {
    let mut command = engine_processes::hidden_command(
        codecs::ffplay_program().unwrap_or_else(|| std::path::PathBuf::from("ffplay")),
    );
    command.args(["-nodisp", "-autoexit", "-loglevel", "quiet"]);

    // Measured gain only; the app's level goes to the mixer session (see `audio_gain_filter`).
    if let Some(filter) = audio_gain_filter(gain) {
        command.args(["-af", &filter]);
    }

    if start.is_finite() && start > 0.0 {
        command.args(["-ss", &format!("{start:.3}")]);
    } else if player_loops_itself(loop_, start) {
        // `-loop 0` with no `-ss`: ffplay loops back to 0:00. Non-looping/mid-file passes exit at
        // EOF (`-autoexit`) and are answered by `wrap_audio_player`.
        command.args(["-loop", "0"]);
    }

    let child = spawn_player(
        command
            .arg(path)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null()),
    )?;

    // `Kind::Player` record: job-scoped with the app and persisted so the next run's reaper ends a
    // player orphaned by a crash; excluded from engine sweeps (`engine_processes::record_player`).
    engine_processes::record_player(FFPLAY_IMAGE_NAME, child.id());
    // Publishes `VIDEO_PID` + image name (`FFPLAY_IMAGE_NAME`) so stray sweeps verify the pid's
    // image before killing (`ffplay_window::kill_stray_video_process`); audio has no other player.
    note_player_process(child.id(), FFPLAY_IMAGE_NAME);
    // INVARIANT: audio ffplay has no window; clear any handle left by a video player so window
    // tracking never reads a stale `VIDEO_HWND`.
    VIDEO_HWND.store(0, Ordering::SeqCst);

    // Level goes to the mixer session asynchronously (never blocks the preview tick); 0 is a
    // slider at 0.0, not a mute (`src/ui/preview_window/audio_session.rs::ask_the_mixer`).
    audio_session::ask_the_mixer(child.id(), volume);

    Some(child)
}

/// `UNIT: seconds` (1.0). Stop-duration floor for reading an FFmpeg pass exit as end-of-file.
///
/// WHY: a stopped player either played its file through or failed to start (no output device, no
/// decoder), and both stop within a moment; elapsed time is the only discriminator. 1.0 s is past
/// every such startup failure and below any hover pass.
/// CONTRACT: ceiling on the threshold, not the threshold itself: `reached_the_end` uses
/// `min(length - offset, AUDIO_WRAP_MINIMUM)` for a known length, so a shorter remaining pass
/// (e.g. `AudioSeek::Random` landing near EOF) needs only its own length elapsed; unknown length
/// uses 1.0 s.
pub(super) const AUDIO_WRAP_MINIMUM: f64 = 1.0;

/// Whether an FFmpeg player's exit counts as reaching the end of the pass it was given.
///
/// CONTRACT: `pass = max(length - offset, 0)` (or `AUDIO_WRAP_MINIMUM` when `length` is `None`);
/// returns `played.as_secs_f64() >= pass.min(AUDIO_WRAP_MINIMUM)`.
/// WHY: container length is a header reading and slightly wrong for some formats, so it is a
/// ceiling, not an exact target; a pass shorter than `AUDIO_WRAP_MINIMUM` is judged against its
/// own remaining length. `offset` = `-ss` start in seconds; `played` = child lifetime.
pub(super) fn reached_the_end(played: Duration, length: Option<f64>, offset: f64) -> bool {
    let pass = length
        .map(|length| (length - offset).max(0.0))
        .unwrap_or(AUDIO_WRAP_MINIMUM);

    played.as_secs_f64() >= pass.min(AUDIO_WRAP_MINIMUM)
}

/// Whether the current sound loops itself: pinned -> `pin_mode_audio_end_of_file == Loop`; hover ->
/// `audio_loop` (default `true`).
///
/// Takes no path on purpose (an earlier version asked whether a path belonged to the pin): during
/// `swap_pinned_media` the incoming sound's player starts before the pin's path is updated, so a
/// path check fell back to the hover switch (default loop = true). A self-looping player
/// (`player_loops_itself`) never exits, so `End of File` was never read and `audio_clock` stood at
/// the file's end from the first pass on (regression test:
/// `src/ui/preview_window/tests/pin_keys.rs::a_sound_a_pin_is_about_to_show_is_begun_with_the_pin_s_end_of_file`).
///
/// GOTCHA: for FFmpeg's player a rule changed while its self-looping player runs is not seen until
/// the player is restarted (seek, resume, swap, take-up);
/// `src/shell/tray/commands/setters.rs::set_pin_end_of_file` documents this. The native engine's
/// self-loop is read live at the seam by `pinned_native_audio_end` (`native_audio_pass_end`), so a
/// pin whose rule moved off `Loop` still ends at the pass seam.
pub(super) fn pin_audio_loops() -> bool {
    if pinned() {
        current_pin_mode_audio_end_of_file() == PinEndOfFile::Loop
    } else {
        current_audio_loop()
    }
}

/// What a pinned sound does at the end of a pass; derived from `PinEndOfFile` by `pinned_pass_end`.
///
/// Single answer read by both end paths — `wrap_audio_player` (FFmpeg exit) and
/// `pinned_native_audio_end` (media engine `audio_ended`) — so one setting cannot diverge between
/// players. Mapping: `Pause` -> `Held` (nothing playing; card held at 0:00, next play restarts from
/// the beginning), `Loop` -> `Wrap`, `Continue` -> `Walk` (same Next-button walk and shuffle;
/// `src/ui/preview_window/pin_walk.rs::ask_pin_walk`).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum PinPassEnd {
    /// Sound restarts at 0:00 (self-looping player, or a new player started by `wrap_audio_player`).
    Wrap,
    /// Ask the pin walk for the next file; caller arms `PinWait` (see `ask_pin_walk`).
    Walk,
    /// Nothing playing, nothing requested: card held at 0:00 so the play button restarts from the
    /// beginning of the file.
    Held,
}

/// Map `PinEndOfFile` -> `PinPassEnd`; pure so the rule is testable without player, file or config
/// (test: `src/ui/preview_window/tests/video_hold.rs::a_pinned_pass_ends_by_the_pins_own_end_of_file`).
pub(super) fn pinned_pass_end(end_of_file: PinEndOfFile) -> PinPassEnd {
    match end_of_file {
        PinEndOfFile::Pause => PinPassEnd::Held,
        PinEndOfFile::Loop => PinPassEnd::Wrap,
        PinEndOfFile::Continue => PinPassEnd::Walk,
    }
}

/// `pinned_pass_end` applied to the current `pin_mode_audio_end_of_file` config value.
pub(super) fn current_pin_pass_end() -> PinPassEnd {
    pinned_pass_end(current_pin_mode_audio_end_of_file())
}

/// Whether a self-looping native engine sound has reached the end of its pass, read off the
/// engine clock: `duration > 0` and `position >= duration - A_PASS_END_SEAM`.
///
/// WHY the clock, not `audio_ended()`: an engine begun with `SetLoop(true)` reports no `ENDED`
/// and its clock wraps to 0 instead of standing at the length, so the seam is the only moment the
/// pin's `End of File` rule can be applied to it. Same seam `a_sound_has_gone_round` uses for the
/// app-clock (FFmpeg) player; 50 ms is ~3 ticks of the 16 ms audio cadence.
pub(super) fn native_sound_reached_the_seam(position: Option<f64>, duration: Option<f64>) -> bool {
    match (position, duration) {
        (Some(position), Some(duration)) if duration > 0.0 => {
            position.is_finite() && position >= duration - A_PASS_END_SEAM
        }
        _ => false,
    }
}

/// Pure pass-end decision for a pinned sound played by the Windows media engine, from the pin's
/// `End of File` rule, whether the engine session was begun with its own loop (`looping`, see
/// `video_player::session_loops`), `audio_ended()` (`ended`) and the engine clock.
///
/// CONTRACT:
/// - `Loop` (`Wrap`): `Some(Wrap)` only when the session was begun *without* its loop and has
///   ended (`!looping && ended`) — the tick begins it again at 0:00 under the pin's loop. A
///   session begun with its loop wraps itself, so `None` (the clock at the loop seam is ignored,
///   including `audio_ended()`'s `at >= length` leg).
/// - `Jump`/`Pause` (`Walk`/`Held`): a session begun with its loop never fires `ENDED`, so its pass
///   end is the clock at the seam (`native_sound_reached_the_seam`); a session begun once ends by
///   `ended` (`audio_ended`: the `ENDED` flag or a non-paused clock at/past container length).
///
/// Test: `src/ui/preview_window/tests/pin_keys.rs::native_audio_pass_end_reads_a_looping_engines_seam_and_restarts_a_stopped_one`.
pub(super) fn native_audio_pass_end(
    end_of_file: PinEndOfFile,
    looping: bool,
    ended: bool,
    position: Option<f64>,
    duration: Option<f64>,
) -> Option<PinPassEnd> {
    let end = pinned_pass_end(end_of_file);
    match end {
        PinPassEnd::Wrap => (!looping && ended).then_some(PinPassEnd::Wrap),
        _ => {
            let passed = if looping {
                native_sound_reached_the_seam(position, duration)
            } else {
                ended
            };

            passed.then_some(end)
        }
    }
}

/// Pass end for a pinned sound played by the Windows media engine: `Some(Wrap)` when a session
/// begun once reached its end under `End of File = Loop` (the tick restarts it), `Some(Walk)` or
/// `Some(Held)` at the pass end of a non-looping rule, `None` otherwise (not pinned / different
/// path / not playing / mid-pass / a looping session under `Loop`).
///
/// `start_audio_playback_at` begins the engine with `loop_ = pin_audio_loops()`; the session's own
/// `loop_` (`video_player::session_loops`) is what decides how the end is reached, NOT the current
/// rule alone: a pin can inherit a hover's looping session (`take_up_pinned_audio`) or the rule can
/// move under a standing pin. `path` is required because the engine holds one sound at a time: a
/// file it is not playing has not ended, whatever the on-screen clock says.
pub(super) fn pinned_native_audio_end(path: &Path) -> Option<PinPassEnd> {
    if !(pinned() && pinned_path().as_deref() == Some(path)) {
        return None;
    }
    if video_player::playing_path().as_deref() != Some(path) {
        return None;
    }

    let file_duration = audio_track::playable(path).and_then(|track| track.duration);

    native_audio_pass_end(
        current_pin_mode_audio_end_of_file(),
        video_player::session_loops(),
        video_player::audio_ended(),
        video_player::position(),
        native_length(file_duration, video_player::duration()),
    )
}

/// Wrap an FFmpeg sound's finished pass: restart at 0:00 (looping), ask the pin walk
/// (`PinPassEnd::Walk`), or hold the card at 0:00 (`PinPassEnd::Held`).
///
/// Precondition: `media.video_process` holds the FFmpeg player this preview started (hover or
/// pin). `try_wait() == Ok(None)` means still running -> return.
///
/// Exited child cleanup: `VIDEO_HWND = 0`, `VIDEO_PID` CAS to 0, `clear_player_image(pid)`,
/// `engine_processes::forget(pid)`, `refresh_a_player_may_be_running()`.
///
/// Not `reached_the_end(played, length, *offset)` -> failed start/decode: `*started = None`, dirty
/// card, return (no clock, no restart).
///
/// End-of-pass decision:
/// - Pinned (`pinned() && pinned_path() == Some(path)`): `current_pin_pass_end()`. `Walk` -> dirty,
///   `ask_pin_walk(path, 1, anchor)`, `*wait = Some(PinWait::new())`, return — the app clock
///   (`*started`/`*offset`) is KEPT so the card stays at the end of the pass
///   (`elapsed.min(duration)`) until the next file installs; clearing it repainted the facts/clock
///   row with `elapsed = None` on every auto-jump (the played number vanished, the facts box
///   widened and the facts line re-laid out mid-gap — a flash a manual Next never shows). The
///   player is gone (`media.video_process` is None) and `pinned_audio_chrome` reads the live
///   player, so the card shows the play glyph meanwhile. `Held` -> `*started = None`,
///   `*paused = Some(0.0)`, dirty, return. `Wrap` falls through.
/// - Hover: `!current_audio_loop()` -> `*started = None`, dirty, return (plays once).
///
/// Restart: `start_audio_playback(path, media, 0.0)` starts the whole file from 0:00 (it loops
/// itself when `pin_audio_loops()` is true — see `player_loops_itself`). On success
/// `*started = Some(Instant::now())`, `*offset = 0.0`; on failure `*started = None`.
/// `AUDIO_CARD_DIRTY` forces the card repaint now instead of waiting up to `AUDIO_CARD_REPAINT`
/// (250 ms): the clock moved from EOF to 0:00.
/// GOTCHA: `start_audio_playback` uses `current_audio_volume()` (tray `Volume → Audio` or detached
/// window's remembered level), not `pinned_audio_level()`. A pinned sound with a pin-specific level
/// restarts at the tray level after its first pass; `restart_pinned_audio` is the path that keeps
/// the pin level.
pub(super) fn wrap_audio_player(
    media: &mut MediaData,
    path: &Path,
    started: &mut Option<Instant>,
    offset: &mut f64,
    paused: &mut Option<f64>,
    wait: &mut Option<PinWait>,
    anchor: Option<NavCategory>,
) {
    let Some(process) = media.video_process.as_mut() else {
        return;
    };

    // `media.video_process` holds only the FFmpeg player this preview started; `try_wait() ==
    // Ok(None)` means still running, so nothing to wrap.
    if matches!(process.try_wait(), Ok(None)) {
        return;
    }

    let played = started.map(|at| at.elapsed()).unwrap_or_default();
    let length = audio_track::playable(path).and_then(|track| track.duration);

    // Player confirmed exited: clear `VIDEO_PID`, `VIDEO_HWND`, image and persisted record rather
    // than leaving them to the stray sweep (same cleanup as `ffplay_window::is_video_process_running`).
    let pid = process.id();
    media.video_process = None;
    VIDEO_HWND.store(0, Ordering::SeqCst);
    let _ = VIDEO_PID.compare_exchange(pid, 0, Ordering::SeqCst, Ordering::SeqCst);
    ffplay_window::clear_player_image(pid);
    engine_processes::forget(pid);
    refresh_a_player_may_be_running();

    // Not a real pass end (failed start/decode): drop the clock, never restart.
    if !reached_the_end(played, length, *offset) {
        *started = None;
        AUDIO_CARD_DIRTY.store(true, Ordering::Release);
        return;
    }

    // Pinned: apply `current_pin_pass_end()`. Hover: stop unless `current_audio_loop()`.
    if pinned() && pinned_path().as_deref() == Some(path) {
        match current_pin_pass_end() {
            PinPassEnd::Wrap => {}
            PinPassEnd::Walk => {
                // KEEP `started`/`offset`: the clock stands at the end of the pass while the walk
                // and the next file's load are in flight (see the doc above).
                AUDIO_CARD_DIRTY.store(true, Ordering::Release);

                ask_pin_walk(path.to_path_buf(), 1, anchor);
                *wait = Some(PinWait::new());
                return;
            }
            // Held at 0:00, not at EOF: a press restarts from the held second, so holding at the
            // end would replay the last instant and stop again (`toggle_pinned_audio`).
            PinPassEnd::Held => {
                *started = None;
                *paused = Some(0.0);
                AUDIO_CARD_DIRTY.store(true, Ordering::Release);
                return;
            }
        }
    } else if !current_audio_loop() {
        *started = None;
        AUDIO_CARD_DIRTY.store(true, Ordering::Release);
        return;
    }

    // Restart: whole file from 0:00 via `start_audio_playback` — same stray sweep and arrival test
    // as a hover, but volume comes from `current_audio_volume()`, not the pin's level (see GOTCHA).
    start_audio_playback(path, media, 0.0);

    if media.video_process.is_some() {
        *started = Some(Instant::now());
        *offset = 0.0;
    } else {
        *started = None;
    }

    // Dirty now: the card moved from end-of-pass back to 0:00 and would otherwise show the old
    // clock until the next `AUDIO_CARD_REPAINT` (250 ms) tick (`AUDIO_CARD_DIRTY`).
    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
}

/// Pass end owed by a pin take-up: `path` = sound taken up; `from` = the self-looping player's
/// clock high-water mark in seconds (starts at the take-up position `played`, raised each tick by
/// `note_the_owed_pass_end_position`; the fall-back seam baseline in `a_sound_has_gone_round`).
#[derive(Clone, Debug, PartialEq)]
pub(super) struct OwedEnd {
    pub(super) path: PathBuf,
    pub(super) from: f64,
}

/// Global debt slot (`Mutex<Option<OwedEnd>>`) for the pass end a pin take-up owes the current
/// sound; set by `owe_a_pass_end`, cleared by `drop_the_owed_pass_end` or
/// `end_a_sound_a_pin_took_up`.
///
/// WHY: a pin can come up on a sound the hover already plays. If the hover started a self-looping
/// player (`player_loops_itself`) while the pin's rule differs, no pass ever ends and `End of File`
/// is unreachable. Restarting at take-up caused an audible gap mid-phrase (only on a file's first
/// pin, because a remembered position starts mid-file and is not self-looping). Instead play the
/// pass out and apply the pin rule at the seam when `a_sound_has_gone_round` fires
/// (`end_a_sound_a_pin_took_up`). A fresh start (`start_audio_playback_at`) or owner mismatch drops
/// the debt.
static A_PASS_END_IS_OWED: Lazy<Mutex<Option<OwedEnd>>> = Lazy::new(|| Mutex::new(None));

/// `UNIT: seconds` (0.05). Near-EOF threshold: `position >= duration - A_PASS_END_SEAM` reads as
/// pass end (`a_sound_has_gone_round`).
///
/// WHY 50 ms: a self-looping player never exits, so the tick-sampled clock is the only seam
/// detector; an exact `position >= duration` can fall between two ticks. The 50 ms cut is the tail
/// the next pass repeats anyway.
pub(super) const A_PASS_END_SEAM: f64 = 0.05;

/// `UNIT: seconds` (0.5). Fall-back threshold: `position + A_PASS_END_MARGIN < from` reads as a
/// wrapped clock rather than jitter (`a_sound_has_gone_round`). Also the minimum time-to-EOF for a
/// take-up to wait for the seam instead of restarting: `duration - played > A_PASS_END_MARGIN`
/// (`a_pass_end_is_owed`), and the minimum already-played position for the debt's wrap baseline to
/// be readable (`played > A_PASS_END_MARGIN`).
pub(super) const A_PASS_END_MARGIN: f64 = 0.5;

/// Whether a pin take-up leaves a rule change for the pass seam instead of restarting the player:
/// `a_taken_up_sound_is_begun_again(player, hover_loops, pin_loops, from)` AND `played` is past
/// `A_PASS_END_MARGIN` AND `duration` is known AND `duration - played > A_PASS_END_MARGIN`.
///
/// `false` -> restart immediately (`take_up_pinned_audio`): no seam exists without a known length;
/// an end within `A_PASS_END_MARGIN` is next tick, where a restart is indistinguishable; and a
/// take-up within the first `A_PASS_END_MARGIN` of the file has no wrap baseline (`from`), so the
/// engine-clock wrap couldn't be told from jitter — a restart there is equally inaudible.
pub(super) fn a_pass_end_is_owed(
    player: Player,
    hover_loops: bool,
    pin_loops: bool,
    from: f64,
    played: f64,
    duration: Option<f64>,
) -> bool {
    if !a_taken_up_sound_is_begun_again(player, hover_loops, pin_loops, from) {
        return false;
    }
    if !(played.is_finite() && played > A_PASS_END_MARGIN) {
        return false;
    }

    duration.is_some_and(|duration| duration - played > A_PASS_END_MARGIN)
}

/// Whether a sound's pass has come round at the seam: `position >= duration - A_PASS_END_SEAM`
/// (app-clock player held at length, `audio_clock`) OR
/// `position + A_PASS_END_MARGIN < from` (native engine clock wrapping to 0).
///
/// WHY measure the fall against `from` (take-up seconds) and not 0: `from` is the one position both
/// clock shapes were seen at. Test:
/// `src/ui/preview_window/tests/pin_keys.rs::a_sound_has_gone_round_at_its_end_or_a_clock_that_fell_back`.
pub(super) fn a_sound_has_gone_round(position: f64, from: f64, duration: f64) -> bool {
    position + A_PASS_END_MARGIN < from || position >= duration - A_PASS_END_SEAM
}

/// Store the pass-end debt for `path` at take-up position `from` (seconds);
/// poison-recovering write to `A_PASS_END_IS_OWED`.
pub(super) fn owe_a_pass_end(path: &Path, from: f64) {
    *A_PASS_END_IS_OWED
        .lock()
        .unwrap_or_else(|owed| owed.into_inner()) = Some(OwedEnd {
        path: path.to_path_buf(),
        from,
    });
}

/// Raise the owed pass end's seam baseline (`OwedEnd::from`) to `position` when the clock has
/// moved past it: the baseline is the high-water mark of the self-looping player's clock, so the
/// wrap arm of `a_sound_has_gone_round` (`position + A_PASS_END_MARGIN < from`) still reads a
/// wrap the tick's near-EOF sample missed (a stalled tick spanning the last 50 ms). No-op when no
/// debt is owed, the debt is another file's, or `position` is not higher.
pub(super) fn note_the_owed_pass_end_position(path: &Path, position: f64) {
    if !position.is_finite() {
        return;
    }

    if let Ok(mut owed) = A_PASS_END_IS_OWED.lock() {
        if let Some(owed) = owed.as_mut() {
            if owed.path == path && position > owed.from {
                owed.from = position;
            }
        }
    }
}

/// Clear the owed pass end: answered, superseded by a fresh start, or its sound is gone.
/// GOTCHA: ignores a poisoned lock (`if let Ok`), leaving the debt set.
pub(super) fn drop_the_owed_pass_end() {
    if let Ok(mut owed) = A_PASS_END_IS_OWED.lock() {
        *owed = None;
    }
}

/// Test-only reader of `A_PASS_END_IS_OWED`; clones the debt (`#[cfg(test)]`).
#[cfg(test)]
pub(super) fn owed_pass_end() -> Option<OwedEnd> {
    A_PASS_END_IS_OWED.lock().ok().and_then(|owed| owed.clone())
}

/// Apply a take-up pass-end debt once `a_sound_has_gone_round` reports the seam; called each tick
/// before `pinned_native_audio_end` (see `A_PASS_END_IS_OWED`).
///
/// ORDER: clone debt (return if none) -> drop on owner mismatch (not pinned / path != pinned path /
/// `owed.path != path`) -> drop if `current_pin_pass_end() == Wrap` (running player already loops)
/// -> return if `paused.is_some()` (no player; debt left for next start to drop) -> require a
/// playable track and `audio_clock` position + duration -> wait for seam -> drop debt -> stop the
/// player `playing_player` names (`video_player::stop` / `kill_player_process`) -> drop the app
/// clock (`*started = None`, `*offset = 0.0`) EXCEPT an FFmpeg `Walk`: that one keeps them so the
/// card stays at the end of the pass while the walk is out (same as `wrap_audio_player`'s Walk) ->
/// `Walk`: `ask_pin_walk` + `PinWait`; `Held`: `*paused = Some(0.0)` -> dirty card.
///
/// Never starts a player mid-phrase. Stop lands up to `A_PASS_END_SEAM` before exact EOF for the
/// app-clock shape, or after the wrap is seen for the native clock (the debt's baseline is raised
/// each tick, `note_the_owed_pass_end_position`, so a missed seam sample still reads the wrap).
pub(super) fn end_a_sound_a_pin_took_up(
    media: &mut MediaData,
    path: &Path,
    started: &mut Option<Instant>,
    offset: &mut f64,
    paused: &mut Option<f64>,
    wait: &mut Option<PinWait>,
    anchor: Option<NavCategory>,
) {
    let Some(owed) = A_PASS_END_IS_OWED.lock().ok().and_then(|owed| owed.clone()) else {
        return;
    };

    // Debt belongs only to the sound the pin took up: a hover end, pin teardown or step to another
    // file drops it instead of letting it misfire (fresh start also drops it, `start_audio_playback_at`).
    if !(pinned() && pinned_path().as_deref() == Some(path) && owed.path == path) {
        drop_the_owed_pass_end();
        return;
    }

    // Pin now wants Loop: the running player already loops; debt is stale.
    let end = current_pin_pass_end();
    if end == PinPassEnd::Wrap {
        drop_the_owed_pass_end();
        return;
    }

    // Held sound has no player running: its clock is the held second, not a pass reading; leave the
    // debt for the next player start to drop.
    if paused.is_some() {
        return;
    }

    let Some(track) = audio_track::playable(path) else {
        return;
    };
    let (position, duration) = audio_clock(path, *started, *offset, None);
    let (Some(position), Some(duration)) = (position, duration) else {
        return;
    };
    if !a_sound_has_gone_round(position, owed.from, duration) {
        note_the_owed_pass_end_position(path, position);
        return;
    }

    drop_the_owed_pass_end();

    let player = playing_player(path, &track);
    match player {
        Player::Native => video_player::stop(),
        Player::Ffmpeg => kill_player_process(media),
    }
    // ORDER: FFmpeg `Walk` keeps `started`/`offset` so the clock stays at the end of the pass while
    // the walk/load is in flight (`wrap_audio_player`'s Walk does the same); every other end drops
    // the app clock: `Held` holds at 0:00, `Wrap` returns (its caller restarts), Native reads the
    // stopped engine's clock.
    if player == Player::Native || end != PinPassEnd::Walk {
        *started = None;
        *offset = 0.0;
    }

    match end {
        PinPassEnd::Walk => {
            ask_pin_walk(path.to_path_buf(), 1, anchor);
            *wait = Some(PinWait::new());
        }
        PinPassEnd::Held => *paused = Some(0.0),
        PinPassEnd::Wrap => return,
    }

    AUDIO_CARD_DIRTY.store(true, Ordering::Release);
}

/// Duration (seconds) of a native-engine sound: file's own `from_file` first, engine's
/// `from_engine` fallback.
///
/// Both normally come from the same Windows container-header read; the exception is a raw AAC
/// stream, whose file length is frame-counted (`counted_length` ->
/// `src/readers/aac_stream.rs::duration`) while the engine estimates from bitrate (seconds or
/// minutes off). The file's number is what the card bar and seek use. Test:
/// `src/ui/preview_window/tests/pin_keys.rs::a_native_sounds_length_is_the_one_its_own_file_answers_for`.
///
/// WHY plain `Option<f64>` args rather than a session: the session is a preview-thread
/// thread-local; the rule must be testable without one (same shape as `player_for_gain`,
/// `a_sound_that_is_held` above).
pub(super) fn native_length(from_file: Option<f64>, from_engine: Option<f64>) -> Option<f64> {
    from_file.or(from_engine)
}

/// Position and duration (seconds) for a sound's card: engine clock for `Player::Native`, app clock
/// (`from + started.elapsed()`) for FFmpeg (`ffplay` reports no position).
///
/// `(None, None)` when `path` is not playable (`audio_track::playable`). `paused_at` wins first:
/// `(Some(at), track.duration)` for any player — holds the shown second for a key-held FFmpeg
/// sound, a `PinPassEnd::Held` pass end (`wrap_audio_player` for FFmpeg; the
/// `pinned_native_audio_end` Held arm in `event_loop` for the engine), and
/// `end_a_sound_a_pin_took_up`. A key-held native sound
/// (`src/ui/preview_window/pin_playback.rs::toggle_pinned_audio`) stays out of this branch by
/// leaving `paused_at` `None` and reads the engine's own paused clock.
///
/// Native (`started.is_none() && playing_player == Native`):
/// `(video_player::position(), native_length(track.duration, video_player::duration()))`. The
/// engine was sought to its start position itself, so its position already includes the offset.
///
/// FFmpeg: `elapsed = started.map(|at| from + at.elapsed().as_secs_f64())` (`from` = seconds the
/// sound was dropped in at, so a mid-file start draws its middle, not 0:00). With `duration > 0`:
/// - `player_loops_itself(pin_audio_loops(), from)` -> `elapsed % duration`: a self-looping player
///   never exits, so its clock is the only position source (same rule as
///   `src/ui/preview_window/pin_playback.rs::transport_clock`).
/// - otherwise -> `elapsed.min(duration)`: clamped, never wrapped; the pass ends at the player's
///   exit, not at the container header length (`reached_the_end`). Wrapping on a short header made
///   the bar jump to 0:00 before EOF and back at the real pass end.
///
/// Without a usable duration the elapsed value passes through unchanged; duration returned is
/// `track.duration`.
pub(super) fn audio_clock(
    path: &Path,
    started: Option<Instant>,
    from: f64,
    paused_at: Option<f64>,
) -> (Option<f64>, Option<f64>) {
    let Some(track) = audio_track::playable(path) else {
        return (None, None);
    };

    if let Some(at) = paused_at {
        return (Some(at), track.duration);
    }

    // Engine clock only for a native sound with no app-started player (`started.is_none()`). FFmpeg
    // (including a probed-native file routed to FFmpeg by a normalization gain, `playing_player`)
    // reports no position and uses the `started` app clock below.
    if started.is_none() && playing_player(path, &track) == Player::Native {
        // Engine was sought to `start` by `play_audio`/`Session::begin`, so its position already
        // includes the start offset; do not add `from`.
        return (
            video_player::position(),
            native_length(track.duration, video_player::duration()),
        );
    }

    let elapsed = started.map(|at| from + at.elapsed().as_secs_f64());

    // Non-self-looping player (`!player_loops_itself`): clamp `elapsed.min(duration)`, never wrap;
    // the pass ends at the player's exit (`wrap_audio_player`), not at container header length
    // (`reached_the_end`; a short header would jump the bar to 0:00 before EOF and back on the real
    // pass end — the clock must not declare pass end).
    // Self-looping player: no exit exists, so the clock is the only position source and wraps
    // modulo duration (`elapsed % duration`; see `player_loops_itself`).
    let position = match (elapsed, track.duration) {
        (Some(elapsed), Some(duration)) if duration > 0.0 => {
            if player_loops_itself(pin_audio_loops(), from) {
                // Modulo across passes keeps the bar moving for a self-looping player; same rule
                // as a pinned film's `transport_clock` (`src/ui/preview_window/pin_playback.rs::transport_clock`).
                Some(elapsed % duration)
            } else {
                Some(elapsed.min(duration))
            }
        }
        (elapsed, _) => elapsed,
    };

    (position, track.duration)
}
