use super::*;

#[test]
fn avoid_mode_reads_back_what_it_writes() {
    for mode in [
        AvoidMode::Off,
        AvoidMode::Filename,
        AvoidMode::FilenameColumn,
        AvoidMode::Details,
    ] {
        let written = mode.as_str();
        assert_eq!(
            AvoidMode::from_str(written),
            Some(mode),
            "`{written}` read back"
        );
    }

    assert_eq!(AvoidMode::from_str("  DETAILS "), Some(AvoidMode::Details));
    assert_eq!(
        AvoidMode::from_str("every column"),
        None,
        "a value that names no way of avoiding is not one"
    );
}

/// Fresh config avoids the name alone.
/// CONTRACT: `AppConfig::default().avoid_mode == AvoidMode::Filename` (`DEFAULT_AVOID_MODE`);
/// a file with no `avoid_mode` key keeps it.
#[test]
fn a_fresh_configuration_avoids_the_name_alone() {
    assert_eq!(AppConfig::default().avoid_mode, AvoidMode::Filename);
}

#[test]
fn office_engine_idle_reads_back_what_it_writes() {
    for idle in [
        EngineIdle::Away,
        EngineIdle::Seconds(0),
        EngineIdle::Seconds(30),
        EngineIdle::Seconds(60),
        EngineIdle::Seconds(300),
        EngineIdle::Seconds(600),
        EngineIdle::Seconds(1800),
        EngineIdle::Seconds(3600),
        EngineIdle::Seconds(MAX_OFFICE_ENGINE_IDLE_SECS),
        EngineIdle::Indefinite,
    ] {
        let written = idle.as_str();
        assert_eq!(
            EngineIdle::from_str(&written),
            Some(idle),
            "`{written}` read back"
        );
    }

    assert_eq!(EngineIdle::Away.as_str(), "away");
}

#[test]
fn office_engine_idle_takes_the_words_a_person_would_write() {
    for written in ["indefinitely", "Indefinite", " forever ", "ALWAYS"] {
        assert_eq!(
            EngineIdle::from_str(written),
            Some(EngineIdle::Indefinite),
            "`{written}`"
        );
    }

    for written in ["away", "Away", "until away", "UNTIL_AWAY", " afk "] {
        assert_eq!(
            EngineIdle::from_str(written),
            Some(EngineIdle::Away),
            "`{written}`"
        );
    }

    assert_eq!(
        EngineIdle::from_str(" 900 "),
        Some(EngineIdle::Seconds(900))
    );
    assert_eq!(
        EngineIdle::from_str("999999"),
        Some(EngineIdle::Seconds(MAX_OFFICE_ENGINE_IDLE_SECS)),
        "a number past the ceiling is reduced to it"
    );
    assert_eq!(
        EngineIdle::from_str("soon"),
        None,
        "a value that is neither a time nor a word is not one"
    );
}

#[test]
fn office_engine_idle_expires_on_its_own_clock() {
    let minute = Duration::from_secs(60);

    assert!(
        EngineIdle::Seconds(0).has_expired(Duration::ZERO),
        "an engine let go as soon as it has drawn a page is idle at once"
    );
    assert!(!EngineIdle::Seconds(60).has_expired(minute - Duration::from_secs(1)));
    assert!(EngineIdle::Seconds(60).has_expired(minute));
    assert!(EngineIdle::Seconds(60).has_expired(Duration::from_secs(9_999)));
    assert!(
        !EngineIdle::Indefinite.has_expired(Duration::from_secs(365 * 24 * 60 * 60)),
        "an engine kept for the life of the app never goes idle"
    );
}

/// `Away` expiry is governed by the away timer, not `idle_for`.
/// CONTRACT: `EngineIdle::Away.has_expired` ignores `idle_for` and returns
/// `app::afk::the_run_is_away()`: elapsed `seam::LAST_ACTIVITY_TICK_MS` vs `afk_timer_seconds`
/// (`0` = away once activity recorded; no activity = present).
/// GOTCHA: `app::afk::engine_is_idle` adds a per-engine `idle_for >= timer` cap;
/// `has_expired` does not.
#[test]
fn away_expires_on_the_away_timer_and_not_on_the_engines_clock() {
    use crate::app::afk;
    use crate::app::seam;
    use crate::CONFIG;

    // ORDER: mutates process-global `CONFIG.afk_timer_seconds` and activity clock; hold the
    // preview-test room and restore both before return.
    let _room = crate::ui::preview_window::tests::the_room_to_itself();
    let year = Duration::from_secs(365 * 24 * 60 * 60);

    let timer = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    // `LAST_ACTIVITY_TICK_MS == 0` (no activity yet) answers present, not away.
    afk::reset_activity_for_test();
    assert!(!EngineIdle::Away.has_expired(year));

    // `note_activity()` stamps now; `Away` stays present regardless of `idle_for`.
    afk::note_activity();
    assert!(!EngineIdle::Away.has_expired(year));

    // 59 s < 60 s timer -> present; 60 s boundary -> `until_away() == Some(0)` -> away.
    let now = seam::tick_millis();
    afk::note_activity_at_tick_ms(now.saturating_sub(59_000));
    assert!(
        !EngineIdle::Away.has_expired(year),
        "the timer has not run out a second before it"
    );
    afk::note_activity_at_tick_ms(now.saturating_sub(60_000));
    assert!(
        EngineIdle::Away.has_expired(Duration::ZERO),
        "the away timer has run out at its own bound, whatever the engine's idle time"
    );

    // `afk_timer_seconds = 0`: any recorded activity (elapsed >= 0) -> away immediately.
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 0;
    }
    afk::note_activity();
    assert!(
        EngineIdle::Away.has_expired(Duration::ZERO),
        "a zero timer lets go as soon as the activity clock has a value"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    afk::reset_activity_for_test();
}

/// `EngineIdle::Away` follows the run-shared last-activity fact.
/// CONTRACT: `seam::LAST_ACTIVITY_TICK_MS` is a `RunFact<AtomicU64>` written by whichever
/// process saw the event, so a value another process wrote is what this process's `Away`
/// reads; `0` = nothing recorded yet = not away.
#[test]
fn away_follows_the_runs_last_activity_fact() {
    use crate::app::afk;
    use crate::app::seam;
    use crate::CONFIG;
    use std::sync::atomic::Ordering;

    let _room = crate::ui::preview_window::tests::the_room_to_itself();
    let year = Duration::from_secs(365 * 24 * 60 * 60);
    let timer = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    afk::reset_activity_for_test();
    assert_eq!(seam::LAST_ACTIVITY_TICK_MS.load(Ordering::Acquire), 0);
    assert!(
        !EngineIdle::Away.has_expired(year),
        "nothing recorded yet is not an away run"
    );

    // Direct store = the write another process would make to the shared run fact.
    seam::LAST_ACTIVITY_TICK_MS.store(
        seam::tick_millis().saturating_sub(60_000),
        Ordering::Release,
    );
    assert!(
        EngineIdle::Away.has_expired(Duration::ZERO),
        "the activity fact the run holds is the one `Away` follows"
    );

    afk::note_activity();
    assert!(
        !EngineIdle::Away.has_expired(year),
        "and recording activity brings the run back"
    );

    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = timer;
    }
    afk::reset_activity_for_test();
}

#[test]
fn beat_hz_reads_back_what_it_writes() {
    for band in [
        BeatHz::Top(MIN_BEAT_HZ),
        BeatHz::Top(1200),
        BeatHz::Top(MAX_BEAT_HZ),
        BeatHz::Off,
    ] {
        let written = band.as_str();
        assert_eq!(
            BeatHz::from_str(&written),
            Some(band),
            "`{written}` read back"
        );
    }
}

#[test]
fn beat_hz_takes_the_words_a_person_would_write() {
    for written in ["off", "Off", " OFF "] {
        assert_eq!(BeatHz::from_str(written), Some(BeatHz::Off), "`{written}`");
    }
    assert_eq!(
        BeatHz::Off.top(),
        None,
        "a card that follows no band has no top"
    );
    assert_eq!(BeatHz::Top(1200).top(), Some(1200));

    assert_eq!(BeatHz::from_str(" 1200 "), Some(BeatHz::Top(1200)));
    assert_eq!(
        BeatHz::from_str("99999"),
        Some(BeatHz::Top(MAX_BEAT_HZ)),
        "a number past the ceiling is reduced to it"
    );
    assert_eq!(
        BeatHz::from_str("3"),
        Some(BeatHz::Top(MIN_BEAT_HZ)),
        "and one below the floor is raised to it"
    );
    assert_eq!(
        BeatHz::from_str("soon"),
        None,
        "a value that is neither a band top nor `off` is not one"
    );
}

/// Missing `beat_hz` keeps the fresh default.
/// CONTRACT: `DEFAULT_BEAT_HZ` = `BeatHz::Top(250)`; other keys do not seed `beat_hz`.
#[test]
fn a_file_without_a_beat_hz_leaves_it_where_it_starts() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "audio_volume", Some("50".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.beat_hz, DEFAULT_BEAT_HZ);
}

/// Vector drawings default to the whole display room.
/// CONTRACT: `vector_scale` default `PreviewScale::FitToScreen` (`DEFAULT_VECTOR_SCALE`),
/// written `"fit"` by `to_ini`.
#[test]
fn a_drawings_scale_starts_at_the_whole_room() {
    let config = AppConfig::default();

    assert_eq!(config.vector_scale, PreviewScale::FitToScreen);
    assert_eq!(config.vector_scale.as_str(), "fit");
}

/// Each picture/page scale is read from its own key.
/// CONTRACT: `preview_scale` (pictures), `vector_scale`, `ebook_scale` (PDF) and
/// `document_scale` are independent; reading one leaves the others at default.
#[test]
fn a_pages_scale_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("400".to_string()));
    ini.set(CONFIG_SECTION, "vector_scale", Some("75".to_string()));
    ini.set(CONFIG_SECTION, "ebook_scale", Some("25".to_string()));
    ini.set(CONFIG_SECTION, "document_scale", Some("10".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.ebook_scale, PreviewScale::Percent(25));
    assert_eq!(config.document_scale, PreviewScale::Percent(10));
    assert_eq!(config.vector_scale, PreviewScale::Percent(75));
    assert_eq!(config.preview_scale, PreviewScale::Percent(400));

    // `ebook_scale` and `document_scale` use the same `PreviewScale::from_str` as the other
    // scales: trimmed words (`Fit to Screen`) and `%` suffixes are accepted.
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "ebook_scale",
        Some(" Fit to Screen ".to_string()),
    );
    ini.set(CONFIG_SECTION, "document_scale", Some("50%".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.ebook_scale, PreviewScale::FitToScreen);
    assert_eq!(config.document_scale, PreviewScale::Percent(50));
}

/// `video_scale` is independent of `preview_scale`.
/// CONTRACT: both default to `Percent(100)` (`DEFAULT_VIDEO_SCALE` / `DEFAULT_PREVIEW_SCALE`),
/// but each key sets only its own field.
#[test]
fn a_videos_scale_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("400".to_string()));
    ini.set(CONFIG_SECTION, "video_scale", Some("50".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.video_scale, PreviewScale::Percent(50));
    assert_eq!(config.preview_scale, PreviewScale::Percent(400));

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "video_scale",
        Some(" Fit to Screen ".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(config.video_scale, PreviewScale::FitToScreen);
}

/// Missing `video_scale` keeps `DEFAULT_VIDEO_SCALE`.
/// CONTRACT: not seeded from `preview_scale` (`DEFAULT_PREVIEW_SCALE` = `Percent(100)`).
#[test]
fn a_file_without_a_video_scale_leaves_it_where_it_starts() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("25".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.preview_scale, PreviewScale::Percent(25));
    assert_eq!(config.video_scale, DEFAULT_VIDEO_SCALE);

    let config = AppConfig::default();

    assert_eq!(config.preview_scale, DEFAULT_PREVIEW_SCALE);
    assert_eq!(config.video_scale, DEFAULT_VIDEO_SCALE);
}

/// `animated_scale` is its own key beside `preview_scale` and `video_scale`.
/// CONTRACT: missing `animated_scale` keeps `DEFAULT_ANIMATED_SCALE` (`Percent(100)`); the
/// other keys do not move it.
#[test]
fn an_animations_scale_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("400".to_string()));
    ini.set(CONFIG_SECTION, "video_scale", Some("75".to_string()));
    ini.set(CONFIG_SECTION, "animated_scale", Some("50".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.animated_scale, PreviewScale::Percent(50));
    assert_eq!(config.video_scale, PreviewScale::Percent(75));
    assert_eq!(config.preview_scale, PreviewScale::Percent(400));

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "animated_scale",
        Some(" Fit to Screen ".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(config.animated_scale, PreviewScale::FitToScreen);

    // Missing `animated_scale` keeps `DEFAULT_ANIMATED_SCALE`, not `preview_scale`.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("25".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.animated_scale, DEFAULT_ANIMATED_SCALE);

    let config = AppConfig::default();

    assert_eq!(config.animated_scale, DEFAULT_ANIMATED_SCALE);
}

/// Sound cards default to 10% of the display room.
/// CONTRACT: `audio_scale` default `Percent(10)` (`DEFAULT_AUDIO_SCALE`,
/// `DEFAULT_AUDIO_SCALE_PERCENT`); `to_ini` writes `"10"` and the tray submenu marks it as
/// the default.
#[test]
fn a_sounds_card_starts_at_a_tenth_of_the_display() {
    let config = AppConfig::default();

    assert_eq!(config.audio_scale, PreviewScale::Percent(10));
    assert_eq!(config.audio_scale, DEFAULT_AUDIO_SCALE);
    assert_eq!(config.audio_scale.as_str(), "10");
}

/// Sound card scale round-trips through the audio cascade.
/// CONTRACT: `PreviewScale::from_audio_str` = `PreviewScale::from_str` with
/// `sanitize_audio_scale_percent`; `as_str` -> `from_audio_str` round-trips every percent
/// 1..=100 (menu offers `src/shell/tray/ids.rs::AUDIO_SCALE_CHOICES`: 5, 7, 10, 15, 20, 25).
#[test]
fn a_sounds_scale_reads_back_what_it_writes() {
    for percent in [5, 10, 15, 20, 25, 100] {
        assert_eq!(
            PreviewScale::from_audio_str(&PreviewScale::Percent(percent).as_str()),
            Some(PreviewScale::Percent(percent)),
            "`{percent}%` read back"
        );
    }
}

/// Hand-edited sound scale is clamped to a share of the display.
/// CONTRACT: `PreviewScale::from_audio_str` maps `0` -> `DEFAULT_AUDIO_SCALE_PERCENT` (10),
/// `> 100` -> `MAX_AUDIO_SCALE_PERCENT` (100), unrecognised -> `None` (caller keeps held
/// value); trims whitespace, case and trailing `%`.
#[test]
fn a_hand_edited_sounds_scale_is_brought_back_to_the_display() {
    assert_eq!(
        PreviewScale::from_audio_str("150"),
        Some(PreviewScale::Percent(100)),
        "a share past the whole display is the whole display"
    );
    assert_eq!(
        PreviewScale::from_audio_str("0"),
        Some(PreviewScale::Percent(10)),
        "a share of nothing is the share a fresh installation starts at"
    );
    assert_eq!(
        PreviewScale::from_audio_str("banana"),
        None,
        "a value that names no share is not one"
    );
    assert_eq!(
        PreviewScale::from_audio_str(" 25% "),
        Some(PreviewScale::Percent(25)),
        "the words a person would write are read for them"
    );
}

/// `audio_scale` is read from its own key beside picture/video/animated scales.
/// CONTRACT: setting one leaves the others at default; missing `audio_scale` keeps
/// `DEFAULT_AUDIO_SCALE` (`Percent(10)`).
#[test]
fn a_sounds_scale_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("400".to_string()));
    ini.set(CONFIG_SECTION, "video_scale", Some("75".to_string()));
    ini.set(CONFIG_SECTION, "animated_scale", Some("50".to_string()));
    ini.set(CONFIG_SECTION, "audio_scale", Some("20".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.audio_scale, PreviewScale::Percent(20));
    assert_eq!(config.video_scale, PreviewScale::Percent(75));
    assert_eq!(config.animated_scale, PreviewScale::Percent(50));
    assert_eq!(config.preview_scale, PreviewScale::Percent(400));

    // `audio_scale` uses the same `PreviewScale::from_audio_str` cascade as
    // `ebook_scale`/`document_scale`; only the sanitize bounds differ.
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "audio_scale",
        Some(" Fit to Screen ".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(config.audio_scale, PreviewScale::FitToScreen);

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "audio_scale", Some("150".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.audio_scale,
        PreviewScale::Percent(100),
        "a hand-edited share past the whole display is the whole display"
    );

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "audio_scale", Some("0".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.audio_scale,
        PreviewScale::Percent(10),
        "a hand-edited share of nothing is the share a fresh installation starts at"
    );

    // Missing `audio_scale` keeps `DEFAULT_AUDIO_SCALE`, not `preview_scale`.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("25".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.preview_scale, PreviewScale::Percent(25));
    assert_eq!(config.audio_scale, DEFAULT_AUDIO_SCALE);

    let config = AppConfig::default();

    assert_eq!(config.audio_scale, DEFAULT_AUDIO_SCALE);
}

/// Ebook (PDF) and document pages default to the whole display room.
/// CONTRACT: `ebook_scale` and `document_scale` default to `PreviewScale::FitToScreen`
/// (`DEFAULT_EBOOK_SCALE` / `DEFAULT_DOCUMENT_SCALE`), written `"fit"` by `to_ini`.
#[test]
fn a_pages_scale_starts_at_the_whole_room() {
    let config = AppConfig::default();

    assert_eq!(config.ebook_scale, PreviewScale::FitToScreen);
    assert_eq!(config.ebook_scale.as_str(), "fit");
    assert_eq!(config.document_scale, PreviewScale::FitToScreen);
    assert_eq!(config.document_scale.as_str(), "fit");
}

/// `vector_scale` reads hand-written scale words.
/// CONTRACT: `PreviewScale::from_str` accepts `fit`, `fit to screen` (+ `-`/`_`/no-space
/// spellings), `N` or `N%`, `screen N` and `N of screen` (`FitToScreenReduced(N)`), case/space
/// insensitive.
#[test]
fn a_drawing_scale_takes_the_words_a_person_would_write() {
    for (written, expected) in [
        ("fit", PreviewScale::FitToScreen),
        ("Fit to Screen", PreviewScale::FitToScreen),
        (" 75 ", PreviewScale::Percent(75)),
        ("25%", PreviewScale::Percent(25)),
        ("10", PreviewScale::Percent(10)),
        ("screen 75", PreviewScale::FitToScreenReduced(75)),
        ("Screen 50", PreviewScale::FitToScreenReduced(50)),
        ("75 of screen", PreviewScale::FitToScreenReduced(75)),
        ("screen-25", PreviewScale::FitToScreenReduced(25)),
        ("screen10", PreviewScale::FitToScreenReduced(10)),
    ] {
        let mut ini = Ini::new();
        ini.set(CONFIG_SECTION, "vector_scale", Some(written.to_string()));

        let config = read_file(&mut ini);

        assert_eq!(config.vector_scale, expected, "`{written}` read back");
    }
}

/// Bitmap scales read the reduced-fit words through the shared cascade.
/// CONTRACT: `preview_scale` / `video_scale` / `animated_scale` all use
/// `PreviewScale::from_str`: `screen N` -> `FitToScreenReduced(N)` (for bitmaps
/// `src/ui/preview_window/preview_scale.rs::bitmap_at_display_scale` maps it to `Percent(N)`,
/// N% of the bitmap's own size), bare `N` -> `Percent(N)`, `fit` -> `FitToScreen`; an
/// unparsable value -> `None`, caller keeps held/default value.
#[test]
fn a_bitmaps_reduced_fit_takes_the_words_a_person_would_write() {
    for (written, expected) in [
        ("screen 75", PreviewScale::FitToScreenReduced(75)),
        (" 75 of screen ", PreviewScale::FitToScreenReduced(75)),
        ("Screen-50", PreviewScale::FitToScreenReduced(50)),
        ("screen10", PreviewScale::FitToScreenReduced(10)),
        ("50", PreviewScale::Percent(50)),
        ("fit", PreviewScale::FitToScreen),
    ] {
        for key in ["preview_scale", "video_scale", "animated_scale"] {
            let mut ini = Ini::new();
            ini.set(CONFIG_SECTION, key, Some(written.to_string()));

            let config = read_file(&mut ini);

            let scale = match key {
                "preview_scale" => config.preview_scale,
                "video_scale" => config.video_scale,
                _ => config.animated_scale,
            };

            assert_eq!(scale, expected, "`{key}` at `{written}` read back");
        }
    }

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "video_scale", Some("screen".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.video_scale, DEFAULT_VIDEO_SCALE,
        "a share with no number in it is not one, so the setting is left where it was"
    );
}

/// Reduced fit round-trips as `screen N`.
/// CONTRACT: `FitToScreenReduced(N).as_str()` == `"screen N"`; `PreviewScale::from_str` reads
/// it back, so a `By Screen` bitmap menu share survives a restart.
#[test]
fn a_bitmaps_reduced_fit_reads_back_what_it_writes() {
    for scale in [
        PreviewScale::FitToScreen,
        PreviewScale::FitToScreenReduced(75),
        PreviewScale::FitToScreenReduced(10),
        PreviewScale::Percent(50),
    ] {
        let written = scale.as_str();

        assert_eq!(
            PreviewScale::from_str(&written),
            Some(scale),
            "`{written}` read back"
        );
    }

    assert_eq!(
        PreviewScale::FitToScreenReduced(75).as_str(),
        "screen 75",
        "the share a reduced fit asks for is what the file is written with"
    );
}

/// `font_scale` is its own key beside the other scales.
/// CONTRACT: reading `font_scale` leaves the other scale keys at default
/// (`DEFAULT_FONT_SCALE` = `Percent(50)`).
#[test]
fn a_specimens_scale_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("400".to_string()));
    ini.set(CONFIG_SECTION, "vector_scale", Some("75".to_string()));
    ini.set(CONFIG_SECTION, "ebook_scale", Some("25".to_string()));
    ini.set(CONFIG_SECTION, "document_scale", Some("10".to_string()));
    ini.set(
        CONFIG_SECTION,
        "font_scale",
        Some(" Fit to Screen ".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(config.font_scale, PreviewScale::FitToScreen);
    assert_eq!(config.vector_scale, PreviewScale::Percent(75));
    assert_eq!(config.ebook_scale, PreviewScale::Percent(25));
    assert_eq!(config.document_scale, PreviewScale::Percent(10));
    assert_eq!(config.preview_scale, PreviewScale::Percent(400));
}

/// `design_scale` is its own key.
/// CONTRACT: default `PreviewScale::FitToScreen` (`DEFAULT_DESIGN_SCALE`); reading it leaves
/// the other scale keys at default.
#[test]
fn a_designs_scale_is_read_from_its_own_key() {
    assert_eq!(DEFAULT_DESIGN_SCALE, PreviewScale::FitToScreen);
    assert_eq!(AppConfig::default().design_scale, DEFAULT_DESIGN_SCALE);

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "vector_scale", Some("75".to_string()));
    ini.set(CONFIG_SECTION, "ebook_scale", Some("25".to_string()));
    ini.set(CONFIG_SECTION, "document_scale", Some("fit".to_string()));
    ini.set(CONFIG_SECTION, "font_scale", Some("50".to_string()));
    ini.set(CONFIG_SECTION, "design_scale", Some(" 10% ".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.design_scale, PreviewScale::Percent(10));
    assert_eq!(config.vector_scale, PreviewScale::Percent(75));
    assert_eq!(config.ebook_scale, PreviewScale::Percent(25));
    assert_eq!(config.document_scale, PreviewScale::FitToScreen);
    assert_eq!(config.font_scale, PreviewScale::Percent(50));
}

/// `model_scale` is its own key; scenes start at the whole room.
/// CONTRACT: default `PreviewScale::FitToScreen` (`DEFAULT_MODEL_SCALE`; a model has no native
/// size); `screen N` parses to `FitToScreenReduced(N)`; reading it leaves the other scale keys
/// at default.
#[test]
fn a_models_scale_is_read_from_its_own_key() {
    assert_eq!(DEFAULT_MODEL_SCALE, PreviewScale::FitToScreen);
    assert_eq!(AppConfig::default().model_scale, DEFAULT_MODEL_SCALE);

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "vector_scale", Some("75".to_string()));
    ini.set(CONFIG_SECTION, "ebook_scale", Some("25".to_string()));
    ini.set(CONFIG_SECTION, "document_scale", Some("fit".to_string()));
    ini.set(CONFIG_SECTION, "font_scale", Some("50".to_string()));
    ini.set(CONFIG_SECTION, "design_scale", Some("75".to_string()));
    ini.set(
        CONFIG_SECTION,
        "model_scale",
        Some(" screen 50 ".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.model_scale,
        PreviewScale::FitToScreenReduced(50),
        "a model is a share of the display, so it is offered the display's shares"
    );
    assert_eq!(config.design_scale, PreviewScale::Percent(75));
    assert_eq!(config.vector_scale, PreviewScale::Percent(75));
    assert_eq!(config.ebook_scale, PreviewScale::Percent(25));
    assert_eq!(config.document_scale, PreviewScale::FitToScreen);
    assert_eq!(config.font_scale, PreviewScale::Percent(50));
}

/// `ttc_face` selects a collection face.
/// CONTRACT: hand-edited Advanced key (no tray row), UNIT: 1-based face index clamped by
/// `sanitize_ttc_face` to `DEFAULT_TTC_FACE..=MAX_TTC_FACE` (`1..=10`); missing -> 1;
/// `src/readers/font_preview/specimen.rs::configured_face` subtracts 1.
#[test]
fn the_face_of_a_collection_is_read_from_its_own_key() {
    let config = AppConfig::default();
    assert_eq!(config.ttc_face, DEFAULT_TTC_FACE);

    for (written, expected) in [
        ("3", 3),
        ("10", MAX_TTC_FACE),
        ("0", DEFAULT_TTC_FACE),
        ("99", MAX_TTC_FACE),
    ] {
        let mut ini = Ini::new();
        ini.set(CONFIG_SECTION, "ttc_face", Some(written.to_string()));

        let mut config = AppConfig::default();
        config.apply_ini(&ini);

        assert_eq!(config.ttc_face, expected, "`{written}` read back");
    }

    // `ttc_face` and `font_scale` are independent keys.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "font_scale", Some("25".to_string()));
    ini.set(CONFIG_SECTION, "ttc_face", Some("2".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.ttc_face, 2);
    assert_eq!(config.font_scale, PreviewScale::Percent(25));
}

/// Font specimens default to half the display room.
/// CONTRACT: `font_scale` default `PreviewScale::Percent(50)` (`DEFAULT_FONT_SCALE`,
/// `DEFAULT_FONT_SCALE_PERCENT`); `to_ini` writes `"50"` and the tray marks it as the
/// default.
#[test]
fn a_specimens_scale_starts_at_half_the_room() {
    let config = AppConfig::default();

    assert_eq!(config.font_scale, PreviewScale::Percent(50));
    assert_eq!(config.font_scale.as_str(), "50");
    assert_eq!(config.font_scale, DEFAULT_FONT_SCALE);
}

/// `font_background` is read only for font specimens.
/// CONTRACT: fonts are their own kind, so only `font_background` is read (no picture/vector
/// fallback); default `DEFAULT_FONT_BACKGROUND` (`White`).
#[test]
fn a_specimens_backdrop_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "font_background",
        Some("checkerboard".to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(config.font_background, TransparentBackground::Checkerboard);

    // Empty file keeps `DEFAULT_FONT_BACKGROUND` (`White`).
    let ini = Ini::new();

    let mut config = AppConfig::default();
    config.apply_ini(&ini);
    assert_eq!(config.font_background, DEFAULT_FONT_BACKGROUND);
}

/// `design_background` is read only for design documents.
/// CONTRACT: `image_background` is read for pictures only; absent `design_background` keeps
/// `DEFAULT_DESIGN_BACKGROUND` (`Checkerboard`).
#[test]
fn a_designs_backdrop_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "image_background",
        Some("white".to_string()),
    );
    ini.set(
        CONFIG_SECTION,
        "design_background",
        Some("checkerboard".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.design_background,
        TransparentBackground::Checkerboard
    );
    assert_eq!(config.image_background, TransparentBackground::White);
}

/// `video_volume` and `audio_volume` are independent UNIT: percent 0..=100 keys.
/// CONTRACT: both clamped by `sanitize_volume` to `MAX_VOLUME` (100); defaults `0`
/// (`DEFAULT_VIDEO_VOLUME`) and `10` (`DEFAULT_AUDIO_VOLUME`); a file with no `audio_volume`
/// key keeps the held/default level; `> 100` clamps to `MAX_VOLUME`.
#[test]
fn reads_each_volume_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "video_volume", Some("35".to_string()));
    ini.set(CONFIG_SECTION, "audio_volume", Some("80".to_string()));

    let config = read_file(&mut ini);
    assert_eq!(config.video_volume, 35);
    assert_eq!(config.audio_volume, 80);

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "video_volume", Some("10".to_string()));
    assert_eq!(
        read_file(&mut older).audio_volume,
        DEFAULT_AUDIO_VOLUME,
        "a file written before the kind existed plays a sound at the level a fresh one does"
    );

    let mut loud = Ini::new();
    loud.set(CONFIG_SECTION, "audio_volume", Some("400".to_string()));
    assert_eq!(
        read_file(&mut loud).audio_volume,
        MAX_VOLUME,
        "a level past the loudest is the loudest, not what the file asked a player for"
    );
}

/// `audio_seek` is read from its own key.
/// CONTRACT: reads `AudioSeek` (`remember` = `DEFAULT_AUDIO_SEEK`, `start`, `middle`, `random`);
/// missing or unrecognised value keeps the held/default value.
#[test]
fn reads_where_a_sound_starts_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "audio_seek", Some("middle".to_string()));
    assert_eq!(read_file(&mut ini).audio_seek, AudioSeek::Middle);

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "audio_volume", Some("35".to_string()));
    assert_eq!(
        read_file(&mut older).audio_seek,
        DEFAULT_AUDIO_SEEK,
        "a file written before the setting existed starts a sound where a fresh one does"
    );

    let mut unknown = Ini::new();
    unknown.set(CONFIG_SECTION, "audio_seek", Some("sideways".to_string()));
    assert_eq!(
        read_file(&mut unknown).audio_seek,
        DEFAULT_AUDIO_SEEK,
        "a value the app cannot read is answered with the way it starts rather than guessed at"
    );
}

/// `pin_mode_audio_seek` is the pin's own start-position key.
/// CONTRACT: `AudioSeek`, default `Start` (`DEFAULT_PIN_MODE_AUDIO_SEEK`), deliberately not
/// hover's `Remember` (`DEFAULT_AUDIO_SEEK`): a pinned sound the user asked to hear starts at
/// the beginning.
#[test]
fn reads_where_a_pinned_sound_starts_from_its_own_key() {
    assert_eq!(
        AppConfig::default().pin_mode_audio_seek,
        DEFAULT_PIN_MODE_AUDIO_SEEK,
        "a pinned sound starts at the beginning unless the file says otherwise"
    );
    assert_eq!(
        DEFAULT_PIN_MODE_AUDIO_SEEK,
        AudioSeek::Start,
        "the pin's setting starts at the beginning, not where a sound was left"
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "pin_mode_audio_seek",
        Some("middle".to_string()),
    );
    assert_eq!(read_file(&mut ini).pin_mode_audio_seek, AudioSeek::Middle);

    // Round-trip: every `AudioSeek::as_str` spelling reads back via `read_file`.
    for seek in [
        AudioSeek::Remember,
        AudioSeek::Start,
        AudioSeek::Middle,
        AudioSeek::Random,
    ] {
        let mut ini = Ini::new();
        ini.set(
            CONFIG_SECTION,
            "pin_mode_audio_seek",
            Some(seek.as_str().to_string()),
        );
        assert_eq!(
            read_file(&mut ini).pin_mode_audio_seek,
            seek,
            "`{}` read back",
            seek.as_str()
        );
    }

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "audio_seek", Some("random".to_string()));
    assert_eq!(
        read_file(&mut older).pin_mode_audio_seek,
        DEFAULT_PIN_MODE_AUDIO_SEEK,
        "a file written before the setting existed starts a pinned sound where a fresh one does, whatever the hover's own setting is"
    );

    let mut unknown = Ini::new();
    unknown.set(
        CONFIG_SECTION,
        "pin_mode_audio_seek",
        Some("sideways".to_string()),
    );
    assert_eq!(
        read_file(&mut unknown).pin_mode_audio_seek,
        DEFAULT_PIN_MODE_AUDIO_SEEK,
        "a value the app cannot read is answered with the way it starts rather than guessed at"
    );

    // `audio_seek` and `pin_mode_audio_seek` are independent keys; setting one does not move
    // the other.
    let mut both = Ini::new();
    both.set(CONFIG_SECTION, "audio_seek", Some("random".to_string()));
    both.set(
        CONFIG_SECTION,
        "pin_mode_audio_seek",
        Some("middle".to_string()),
    );
    let config = read_file(&mut both);
    assert_eq!(config.audio_seek, AudioSeek::Random);
    assert_eq!(config.pin_mode_audio_seek, AudioSeek::Middle);
}

/// Pinned-sound end-of-file and shuffle are two independent keys.
/// CONTRACT: `pin_mode_audio_end_of_file` (`PinEndOfFile`: `pause` | `loop` | `continue`,
/// default `DEFAULT_PIN_MODE_AUDIO_END_OF_FILE` = `Loop`); `pin_mode_audio_shuffle` (bool,
/// default `false` = folder order); missing keeps default, unrecognised keeps held value.
#[test]
fn reads_how_a_pinned_sound_steps_and_ends_from_their_own_keys() {
    assert_eq!(
        AppConfig::default().pin_mode_audio_end_of_file,
        DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
        "a pinned sound goes round at the end of its file unless the file says otherwise"
    );
    assert_eq!(
        DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
        PinEndOfFile::Loop,
        "which is a loop"
    );
    assert!(
        !AppConfig::default().pin_mode_audio_shuffle,
        "and its forward steps take the file beside it unless the file says otherwise"
    );

    // Round-trip: `to_ini` writes `pin_mode_audio_end_of_file` and `pin_mode_audio_shuffle`;
    // `read_file` restores both.
    let mut changed = Ini::new();
    changed.set(
        CONFIG_SECTION,
        "pin_mode_audio_end_of_file",
        Some("continue".to_string()),
    );
    changed.set(
        CONFIG_SECTION,
        "pin_mode_audio_shuffle",
        Some("true".to_string()),
    );

    let mut written = Ini::new();
    written
        .read(ordered_text(&read_file(&mut changed).to_ini()))
        .expect("a file this app wrote is one it can read");
    let config = read_file(&mut written);
    assert_eq!(
        config.pin_mode_audio_end_of_file,
        PinEndOfFile::Continue,
        "a step on is a step on after a restart"
    );
    assert!(
        config.pin_mode_audio_shuffle,
        "and a shuffle is a shuffle after one"
    );

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "audio_seek", Some("random".to_string()));
    let config = read_file(&mut older);
    assert_eq!(
        config.pin_mode_audio_end_of_file, DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
        "a file written before the setting existed ends a pinned sound the way a \
         fresh one does, whatever the hover's own setting is"
    );
    assert!(
        !config.pin_mode_audio_shuffle,
        "and its walk is the folder's own order the same way"
    );

    let mut unknown = Ini::new();
    unknown.set(
        CONFIG_SECTION,
        "pin_mode_audio_end_of_file",
        Some("sideways".to_string()),
    );
    let config = read_file(&mut unknown);
    assert_eq!(
        config.pin_mode_audio_end_of_file, DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
        "a value that names no end of file is answered with the way a fresh \
         configuration ends rather than guessed at"
    );

    // Legacy seeding, once (old keys are never written back, so `differs` drops them):
    // `pin_mode_audio_end_of_file` present wins; else `pin_mode_audio_jump` seeds via
    // `retired_end_of_file` (`to_next` -> `Continue`, shuffle off; `shuffle`/`random` ->
    // `Continue` and `pin_mode_audio_shuffle |= true`).
    let mut retired = Ini::new();
    retired.set(
        CONFIG_SECTION,
        "pin_mode_audio_jump",
        Some("to_next".to_string()),
    );
    let config = read_file(&mut retired);
    assert_eq!(
        config.pin_mode_audio_end_of_file,
        PinEndOfFile::Continue,
        "a step to the next file seeds a step on"
    );
    assert!(
        !config.pin_mode_audio_shuffle,
        "and the file beside it is not a shuffled one"
    );

    let mut retired = Ini::new();
    retired.set(
        CONFIG_SECTION,
        "pin_mode_audio_jump",
        Some("shuffle".to_string()),
    );
    let config = read_file(&mut retired);
    assert_eq!(
        config.pin_mode_audio_end_of_file,
        PinEndOfFile::Continue,
        "a shuffle at the end of a file is a step on too"
    );
    assert!(
        config.pin_mode_audio_shuffle,
        "with the shuffle switch turned on beside it"
    );

    // ORDER: `pin_mode_audio_jump_enabled=false` is applied after the shuffle keys and forces
    // `pin_mode_audio_end_of_file = Pause`; it does not clear `pin_mode_audio_shuffle` (a legacy
    // `shuffle` seed survives unless an explicit shuffle key overrides it).
    let mut retired = Ini::new();
    retired.set(
        CONFIG_SECTION,
        "pin_mode_audio_jump",
        Some("shuffle".to_string()),
    );
    retired.set(
        CONFIG_SECTION,
        "pin_mode_audio_jump_enabled",
        Some("false".to_string()),
    );
    let config = read_file(&mut retired);
    assert_eq!(
        config.pin_mode_audio_end_of_file,
        PinEndOfFile::Pause,
        "a switch that was off leaves the sound where its file ended"
    );
    assert!(
        config.pin_mode_audio_shuffle,
        "and the shuffled walk it described is the walk it still gets"
    );

    // Legacy `pin_mode_audio_loop` is read only when `pin_mode_audio_end_of_file` and
    // `pin_mode_audio_jump` are absent: `false` -> `Continue`; `true` leaves default `Loop`.
    let mut legacy = Ini::new();
    legacy.set(
        CONFIG_SECTION,
        "pin_mode_audio_loop",
        Some("false".to_string()),
    );
    assert_eq!(
        read_file(&mut legacy).pin_mode_audio_end_of_file,
        PinEndOfFile::Continue,
        "a loop off seeds the file beside it"
    );

    let mut legacy = Ini::new();
    legacy.set(
        CONFIG_SECTION,
        "pin_mode_audio_loop",
        Some("true".to_string()),
    );
    assert_eq!(
        read_file(&mut legacy).pin_mode_audio_end_of_file,
        PinEndOfFile::Loop,
        "and a loop on seeds a sound that goes round"
    );
}

/// Hover loops and pinned-video end-of-file read their own keys, with retired aliases.
/// CONTRACT: `video_loop` / `audio_loop` default `true` (`DEFAULT_VIDEO_LOOP` /
/// `DEFAULT_AUDIO_LOOP`); each falls back to retired `video_jump_enabled` /
/// `audio_jump_enabled` only when the new key is absent (new key wins if both present).
/// `pin_mode_video_end_of_file` (default `Loop`) seeds from `pin_mode_video_jump` like audio;
/// `pin_mode_video_jump_enabled=false` -> `Pause`; `pin_mode_video_shuffle` defaults `false`.
#[test]
fn reads_the_hover_loop_and_a_films_end_of_file_from_their_own_keys() {
    assert_eq!(
        AppConfig::default().video_loop,
        DEFAULT_VIDEO_LOOP,
        "a hovered film goes round unless the file says otherwise"
    );
    assert_eq!(
        AppConfig::default().pin_mode_video_end_of_file,
        DEFAULT_PIN_MODE_VIDEO_END_OF_FILE,
        "and a pinned film ends the way a pinned sound does unless the file says otherwise"
    );
    assert!(
        !AppConfig::default().pin_mode_video_shuffle,
        "with its walk the folder's own order"
    );

    let mut renamed = Ini::new();
    renamed.set(
        CONFIG_SECTION,
        "video_jump_enabled",
        Some("false".to_string()),
    );
    renamed.set(
        CONFIG_SECTION,
        "audio_jump_enabled",
        Some("false".to_string()),
    );
    let config = read_file(&mut renamed);
    assert!(
        !config.video_loop,
        "the retired name of the hover's loop is still read"
    );
    assert!(!config.audio_loop, "and so is the sound's");

    let mut both = Ini::new();
    both.set(
        CONFIG_SECTION,
        "video_jump_enabled",
        Some("false".to_string()),
    );
    both.set(CONFIG_SECTION, "video_loop", Some("true".to_string()));
    let config = read_file(&mut both);
    assert!(
        config.video_loop,
        "and the name this build writes is the one that answers where a file holds both"
    );

    let mut retired = Ini::new();
    retired.set(
        CONFIG_SECTION,
        "pin_mode_video_jump",
        Some("to_next".to_string()),
    );
    let config = read_file(&mut retired);
    assert_eq!(
        config.pin_mode_video_end_of_file,
        PinEndOfFile::Continue,
        "a pinned film's retired jump key seeds its end of file"
    );
    assert!(
        !config.pin_mode_video_shuffle,
        "and leaves the shuffle where a fresh configuration has it"
    );
}

/// Pin navigation pool is one key per anchor.
/// CONTRACT: `pin_nav_image` / `pin_nav_video` / `pin_nav_audio` / `pin_nav_others` read
/// `PinNavFileTypes` (`all` | `category`) from own keys; defaults `Category` for
/// image/video/audio and `All` for others (`DEFAULT_PIN_NAV_*`). Unrecognised anchor value
/// keeps held/default; an absent anchor may be seeded once from retired `pin_nav_file_types`
/// (never written back).
#[test]
fn reads_which_files_the_pin_steps_through_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "pin_nav_audio", Some("all".to_string()));
    ini.set(
        CONFIG_SECTION,
        "pin_nav_image",
        Some("category".to_string()),
    );
    ini.set(
        CONFIG_SECTION,
        "pin_nav_video",
        Some("category".to_string()),
    );
    ini.set(
        CONFIG_SECTION,
        "pin_nav_others",
        Some("category".to_string()),
    );
    let config = read_file(&mut ini);
    assert_eq!(config.pin_nav_audio, PinNavFileTypes::All);
    assert_eq!(config.pin_nav_image, PinNavFileTypes::Category);
    assert_eq!(config.pin_nav_video, PinNavFileTypes::Category);
    assert_eq!(config.pin_nav_others, PinNavFileTypes::Category);

    let mut unknown = Ini::new();
    unknown.set(
        CONFIG_SECTION,
        "pin_nav_audio",
        Some("sideways".to_string()),
    );
    assert_eq!(
        read_file(&mut unknown).pin_nav_audio,
        DEFAULT_PIN_NAV_AUDIO,
        "a value the app cannot read is answered with what a fresh one walks rather than \
         guessed at"
    );
    assert_eq!(
        read_file(&mut unknown).pin_nav_image,
        DEFAULT_PIN_NAV_IMAGE,
        "an anchor with no value of its own is one a fresh configuration answers for"
    );

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));
    let config = read_file(&mut older);
    assert_eq!(config.pin_nav_image, DEFAULT_PIN_NAV_IMAGE);
    assert_eq!(config.pin_nav_video, DEFAULT_PIN_NAV_VIDEO);
    assert_eq!(config.pin_nav_audio, DEFAULT_PIN_NAV_AUDIO);
    assert_eq!(config.pin_nav_others, DEFAULT_PIN_NAV_OTHERS);

    // Only retired `pin_nav_file_types` present: seeds all four anchors; `to_ini` never writes
    // it.
    let mut legacy = Ini::new();
    legacy.set(
        CONFIG_SECTION,
        "pin_nav_file_types",
        Some("category".to_string()),
    );
    let config = read_file(&mut legacy);
    assert_eq!(config.pin_nav_image, PinNavFileTypes::Category);
    assert_eq!(config.pin_nav_video, PinNavFileTypes::Category);
    assert_eq!(config.pin_nav_audio, PinNavFileTypes::Category);
    assert_eq!(config.pin_nav_others, PinNavFileTypes::Category);
}

/// `pin_nav_*` keys round-trip under their read names.
/// CONTRACT: `ordered_text`/`to_ini` writes the four anchor keys; retired `pin_nav_file_types`
/// is read for seeding but never written.
/// XREF: `src/config/config/settings_io.rs::SETTING_GROUPS`,
/// `src/config/config/tests/settings.rs::every_setting_the_app_writes_is_one_the_table_names`.
#[test]
fn the_pin_navigation_setting_survives_a_write_and_a_read() {
    let config = AppConfig {
        pin_nav_audio: PinNavFileTypes::All,
        pin_nav_image: PinNavFileTypes::Category,
        ..AppConfig::default()
    };

    let mut written = Ini::new();
    let _ = written.read(ordered_text(&config.to_ini()));
    assert_eq!(
        written.get(CONFIG_SECTION, "pin_nav_audio"),
        Some("all".to_string())
    );
    assert_eq!(
        written.get(CONFIG_SECTION, "pin_nav_image"),
        Some("category".to_string())
    );
    assert_eq!(written.get(CONFIG_SECTION, "pin_nav_file_types"), None);

    let mut read_back = Ini::new();
    read_back
        .read(ordered_text(&config.to_ini()))
        .expect("a file this app wrote is one it can read");
    assert_eq!(
        read_file(&mut read_back).pin_nav_audio,
        PinNavFileTypes::All
    );
    assert_eq!(
        read_file(&mut read_back).pin_nav_image,
        PinNavFileTypes::Category
    );
}

/// `pin_minimize_to` chooses where a minimized pin goes.
/// CONTRACT: reads `PinMinimizeTo` (`bubble` default = `DEFAULT_PIN_MINIMIZE_TO`, `taskbar`);
/// missing or unrecognised keeps default `Bubble`.
#[test]
fn reads_where_a_put_away_pin_goes_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "pin_minimize_to",
        Some("taskbar".to_string()),
    );
    assert_eq!(read_file(&mut ini).pin_minimize_to, PinMinimizeTo::Taskbar);

    let mut unknown = Ini::new();
    unknown.set(
        CONFIG_SECTION,
        "pin_minimize_to",
        Some("sideways".to_string()),
    );
    assert_eq!(
        read_file(&mut unknown).pin_minimize_to,
        DEFAULT_PIN_MINIMIZE_TO,
        "a value the app cannot read is answered with where a fresh pin goes rather than guessed at"
    );

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));
    assert_eq!(
        read_file(&mut older).pin_minimize_to,
        DEFAULT_PIN_MINIMIZE_TO,
        "a file written before the setting existed minimizes the way a fresh one does"
    );
}

/// `pin_minimize_to` is written under its read name and round-trips through
/// `to_ini`/`read_file`.
#[test]
fn the_pin_minimize_setting_survives_a_write_and_a_read() {
    let config = AppConfig {
        pin_minimize_to: PinMinimizeTo::Taskbar,
        ..AppConfig::default()
    };

    let mut written = Ini::new();
    let _ = written.read(ordered_text(&config.to_ini()));
    assert_eq!(
        written.get(CONFIG_SECTION, "pin_minimize_to"),
        Some("taskbar".to_string())
    );

    let mut read_back = Ini::new();
    read_back
        .read(ordered_text(&config.to_ini()))
        .expect("a file this app wrote is one it can read");
    assert_eq!(
        read_file(&mut read_back).pin_minimize_to,
        PinMinimizeTo::Taskbar
    );
}

#[test]
fn pin_scaling_mode_defaults_and_round_trips_through_ini() {
    assert_eq!(
        AppConfig::default().pin_scaling_mode,
        PinScalingMode::UntilResized
    );

    let mut unknown = Ini::new();
    unknown.set(CONFIG_SECTION, "pin_scaling_mode", Some("nope".to_string()));
    assert_eq!(
        read_file(&mut unknown).pin_scaling_mode,
        DEFAULT_PIN_SCALING_MODE
    );

    let config = AppConfig {
        pin_scaling_mode: PinScalingMode::UseScalingSettings,
        ..AppConfig::default()
    };
    let text = ordered_text(&config.to_ini());
    let mut read_back = Ini::new();
    read_back.read(text).expect("valid ini");
    assert_eq!(
        read_back.get(CONFIG_SECTION, "pin_scaling_mode"),
        Some("use_scaling_settings".to_string())
    );
    assert_eq!(
        read_file(&mut read_back).pin_scaling_mode,
        PinScalingMode::UseScalingSettings
    );
}

/// `pin_out_of_focus` chooses what a pin does on focus loss.
/// CONTRACT: reads `PinOutOfFocus` (`nothing` default = `DEFAULT_PIN_OUT_OF_FOCUS`, `close`);
/// missing or unrecognised keeps default `Nothing`.
#[test]
fn pin_out_of_focus_defaults_and_round_trips_through_ini() {
    assert_eq!(
        AppConfig::default().pin_out_of_focus,
        PinOutOfFocus::Nothing
    );
    assert_eq!(
        AppConfig::default().pin_out_of_focus,
        DEFAULT_PIN_OUT_OF_FOCUS
    );

    let mut unknown = Ini::new();
    unknown.set(CONFIG_SECTION, "pin_out_of_focus", Some("nope".to_string()));
    assert_eq!(
        read_file(&mut unknown).pin_out_of_focus,
        DEFAULT_PIN_OUT_OF_FOCUS
    );

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));
    assert_eq!(
        read_file(&mut older).pin_out_of_focus,
        DEFAULT_PIN_OUT_OF_FOCUS,
        "a file written before the setting existed leaves a pin standing as it always did"
    );

    let config = AppConfig {
        pin_out_of_focus: PinOutOfFocus::Close,
        ..AppConfig::default()
    };
    let text = ordered_text(&config.to_ini());
    let mut read_back = Ini::new();
    read_back.read(text).expect("valid ini");
    assert_eq!(
        read_back.get(CONFIG_SECTION, "pin_out_of_focus"),
        Some("close".to_string())
    );
    assert_eq!(
        read_file(&mut read_back).pin_out_of_focus,
        PinOutOfFocus::Close
    );
}

/// Two `Affect Always On Top` switches, each from its own key.
/// CONTRACT: `pin_shortcuts_global_mode_affect_always_on_top` defaults `true`
/// (`DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP`) and lets the pin shortcut reach
/// always-on-top pins; `pin_out_of_focus_affect_always_on_top` defaults `false`
/// (`DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP`), so out-of-focus `Close` leaves
/// always-on-top pins standing. Missing keys keep defaults; each round-trips under its own
/// key.
#[test]
fn affect_always_on_top_switches_default_and_round_trip_through_ini() {
    let defaults = AppConfig::default();
    assert_eq!(
        defaults.pin_out_of_focus_affect_always_on_top,
        DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP
    );
    assert!(!defaults.pin_out_of_focus_affect_always_on_top);
    assert_eq!(
        defaults.pin_shortcuts_global_mode_affect_always_on_top,
        DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP
    );
    assert!(defaults.pin_shortcuts_global_mode_affect_always_on_top);

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));
    let read = read_file(&mut older);
    assert!(!read.pin_out_of_focus_affect_always_on_top);
    assert!(read.pin_shortcuts_global_mode_affect_always_on_top);

    let config = AppConfig {
        pin_out_of_focus_affect_always_on_top: true,
        pin_shortcuts_global_mode_affect_always_on_top: true,
        ..AppConfig::default()
    };
    let text = ordered_text(&config.to_ini());
    let mut read_back = Ini::new();
    read_back.read(text).expect("valid ini");
    assert_eq!(
        read_back.get(CONFIG_SECTION, "pin_out_of_focus_affect_always_on_top"),
        Some("true".to_string())
    );
    assert_eq!(
        read_back.get(
            CONFIG_SECTION,
            "pin_shortcuts_global_mode_affect_always_on_top"
        ),
        Some("true".to_string())
    );
    let read_back = read_file(&mut read_back);
    assert!(read_back.pin_out_of_focus_affect_always_on_top);
    assert!(read_back.pin_shortcuts_global_mode_affect_always_on_top);
}

/// `Shared Across Windows` defaults off.
/// CONTRACT: `pin_always_on_top_affect_detached_window` default `false`
/// (`DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW`): a detached window keeps the
/// always-on-top answer it was detached with; missing key keeps `false`; `true` round-trips
/// under its own key.
#[test]
fn affect_detached_window_defaults_off_and_round_trips_through_ini() {
    let defaults = AppConfig::default();
    assert_eq!(
        defaults.pin_always_on_top_affect_detached_window,
        DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW
    );
    assert!(!defaults.pin_always_on_top_affect_detached_window);

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));
    let read = read_file(&mut older);
    assert!(
        !read.pin_always_on_top_affect_detached_window,
        "a file written before the row existed reads it off"
    );

    let config = AppConfig {
        pin_always_on_top_affect_detached_window: true,
        ..AppConfig::default()
    };
    let text = ordered_text(&config.to_ini());
    let mut read_back = Ini::new();
    read_back.read(text).expect("valid ini");
    assert_eq!(
        read_back.get(CONFIG_SECTION, "pin_always_on_top_affect_detached_window"),
        Some("true".to_string())
    );
    let read_back = read_file(&mut read_back);
    assert!(read_back.pin_always_on_top_affect_detached_window);
}

/// `pin_shortcuts_mode` defaults to `InFocusOnly` and reads older switches.
/// CONTRACT: `PinShortcutsMode` (`global`, `explorer_only`, `in_focus_only`); default
/// `InFocusOnly` (`DEFAULT_PIN_SHORTCUTS_MODE`), legacy booleans false. Legacy
/// `pin_shortcuts_global_mode` / `pin_shortcuts_explorer_only` seed the mode only when
/// `pin_shortcuts_mode` is absent (`global=true` -> `Global`, `explorer_only=true` ->
/// `ExplorerOnly`, explicit `global=false` alone -> `ExplorerOnly`); `pin_shortcuts_mode_in_force`
/// ORs legacy `global_mode` over the mode. All three modes round-trip; `to_ini` writes the
/// mode and both booleans.
#[test]
fn pin_shortcuts_mode_defaults_to_in_focus_only_and_reads_the_older_switches() {
    let defaults = AppConfig::default();
    assert_eq!(defaults.pin_shortcuts_mode, DEFAULT_PIN_SHORTCUTS_MODE);
    assert_eq!(defaults.pin_shortcuts_mode, PinShortcutsMode::InFocusOnly);
    assert_eq!(
        defaults.pin_shortcuts_mode_in_force(),
        PinShortcutsMode::InFocusOnly
    );
    assert!(!defaults.pin_shortcuts_global_mode);
    assert_eq!(
        defaults.pin_shortcuts_explorer_only,
        DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY
    );
    assert!(!defaults.pin_shortcuts_explorer_only);

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));
    let read = read_file(&mut older);
    assert_eq!(
        read.pin_shortcuts_mode_in_force(),
        PinShortcutsMode::InFocusOnly
    );
    assert!(!read.pin_shortcuts_explorer_only);

    let mut older_global = Ini::new();
    older_global.set(
        CONFIG_SECTION,
        "pin_shortcuts_global_mode",
        Some("true".to_string()),
    );
    let read = read_file(&mut older_global);
    assert_eq!(read.pin_shortcuts_mode_in_force(), PinShortcutsMode::Global);
    assert!(read.pin_shortcuts_global_mode);
    assert!(!read.pin_shortcuts_explorer_only);

    let mut older_explorer = Ini::new();
    older_explorer.set(
        CONFIG_SECTION,
        "pin_shortcuts_explorer_only",
        Some("true".to_string()),
    );
    let read = read_file(&mut older_explorer);
    assert_eq!(
        read.pin_shortcuts_mode_in_force(),
        PinShortcutsMode::ExplorerOnly
    );
    assert!(read.pin_shortcuts_explorer_only);

    for mode in [
        PinShortcutsMode::Global,
        PinShortcutsMode::ExplorerOnly,
        PinShortcutsMode::InFocusOnly,
    ] {
        let config = AppConfig {
            pin_shortcuts_mode: mode,
            pin_shortcuts_global_mode: mode == PinShortcutsMode::Global,
            pin_shortcuts_explorer_only: mode == PinShortcutsMode::ExplorerOnly,
            ..AppConfig::default()
        };
        let text = ordered_text(&config.to_ini());
        let mut read_back = Ini::new();
        read_back.read(text).expect("valid ini");
        assert_eq!(
            read_back.get(CONFIG_SECTION, "pin_shortcuts_mode"),
            Some(mode.as_str().to_string())
        );
        let read_back = read_file(&mut read_back);
        assert_eq!(read_back.pin_shortcuts_mode, mode);
        assert_eq!(read_back.pin_shortcuts_mode_in_force(), mode);
    }
}

/// `preview_mode` gates both switches; `toggle_key_target` names what the toggle flips.
/// CONTRACT: `preview_mode` (`both` default = `DEFAULT_PREVIEW_MODE`, `hover_promotion`,
/// `hover_only`, `pin_only`) is checked before `preview_enabled` / `pin_enabled`;
/// `toggle_key_target` (`both`, `hover_only` default = `DEFAULT_TOGGLE_KEY_TARGET`, `pin_only`)
/// applies under `Both`. Missing/unrecognised keys keep defaults. `hover_gate_allows()` =
/// `preview_mode.allows_hover() && preview_enabled`; `pin_gate_allows()` =
/// `preview_mode.allows_pin() && pin_enabled`; `cold_pin_gate_allows()` =
/// `preview_mode.allows_cold_pin() && pin_enabled`. Both keys round-trip.
#[test]
fn preview_mode_and_toggle_key_target_default_and_round_trip_through_ini() {
    let defaults = AppConfig::default();
    assert_eq!(defaults.preview_mode, PreviewMode::Both);
    assert_eq!(defaults.toggle_key_target, ToggleKeyTarget::HoverOnly);
    assert!(defaults.hover_gate_allows() && defaults.pin_gate_allows());

    let mut unknown = Ini::new();
    unknown.set(CONFIG_SECTION, "preview_mode", Some("nope".to_string()));
    unknown.set(
        CONFIG_SECTION,
        "toggle_key_target",
        Some("nope".to_string()),
    );
    let read_unknown = read_file(&mut unknown);
    assert_eq!(read_unknown.preview_mode, DEFAULT_PREVIEW_MODE);
    assert_eq!(read_unknown.toggle_key_target, DEFAULT_TOGGLE_KEY_TARGET);

    let config = AppConfig {
        preview_mode: PreviewMode::PinOnly,
        toggle_key_target: ToggleKeyTarget::Both,
        ..AppConfig::default()
    };
    let text = ordered_text(&config.to_ini());
    let mut read_back = Ini::new();
    read_back.read(text).expect("valid ini");
    assert_eq!(
        read_back.get(CONFIG_SECTION, "preview_mode"),
        Some("pin_only".to_string())
    );
    assert_eq!(
        read_back.get(CONFIG_SECTION, "toggle_key_target"),
        Some("both".to_string())
    );
    let read_back = read_file(&mut read_back);
    assert_eq!(read_back.preview_mode, PreviewMode::PinOnly);
    assert_eq!(read_back.toggle_key_target, ToggleKeyTarget::Both);

    // `preview_mode` gates first: `PinOnly` refuses hover whatever the toggle gates;
    // `preview_enabled = false` / `pin_enabled = false` close their gate regardless of mode.
    assert!(!read_back.hover_gate_allows() && read_back.pin_gate_allows());

    // `HoverPromotion` writes `hover_promotion`, allows hover and pin gates, refuses cold press
    // (`PreviewMode::allows_cold_pin` is false).
    let promotion = AppConfig {
        preview_mode: PreviewMode::HoverPromotion,
        ..AppConfig::default()
    };
    let text = ordered_text(&promotion.to_ini());
    let mut read_promotion = Ini::new();
    read_promotion.read(text).expect("valid ini");
    assert_eq!(
        read_promotion.get(CONFIG_SECTION, "preview_mode"),
        Some("hover_promotion".to_string())
    );
    let promotion = read_file(&mut read_promotion);
    assert_eq!(promotion.preview_mode, PreviewMode::HoverPromotion);
    assert!(
        promotion.hover_gate_allows()
            && promotion.pin_gate_allows()
            && !promotion.cold_pin_gate_allows(),
        "promotion allows the hover and the pin it promotes, and no cold pin"
    );
    // `HoverPromotion` + `preview_enabled = false`: hover gate closed, `pin_enabled` gate still
    // open, no hover to promote.
    let promotion_hover_off = AppConfig {
        preview_mode: PreviewMode::HoverPromotion,
        preview_enabled: false,
        ..AppConfig::default()
    };
    assert!(!promotion_hover_off.hover_gate_allows() && promotion_hover_off.pin_gate_allows());
    assert!(PreviewMode::Both.allows_cold_pin() && PreviewMode::PinOnly.allows_cold_pin());
    assert!(!PreviewMode::HoverOnly.allows_cold_pin());
    let hover_off = AppConfig {
        preview_enabled: false,
        ..AppConfig::default()
    };
    assert!(!hover_off.hover_gate_allows() && hover_off.pin_gate_allows());
    let pin_off = AppConfig {
        pin_enabled: false,
        ..AppConfig::default()
    };
    assert!(pin_off.hover_gate_allows() && !pin_off.pin_gate_allows());
}

/// `solo_pin_mode` (`Preview Settings -> Document -> Pin Mode -> Full Mode in Solo Pin Mode`)
/// defaults `false` and affects only hand-invoked pins.
/// CONTRACT: default `false` (`DEFAULT_SOLO_PIN_MODE`), round-trips.
/// `only_a_hand_invoked_pin_is_available()` = `!hover_gate_allows() && cold_pin_gate_allows()`,
/// true only for `PinOnly` + pin gate or `Both` + hover gate off + pin gate.
/// `pinned_document_starts_full()` = `pdf_full_mode && (solo_pin_mode ||
/// !only_a_hand_invoked_pin_is_available())`.
#[test]
fn solo_pin_mode_defaults_off_and_decides_only_the_hand_invoked_pin_gates() {
    let defaults = AppConfig::default();
    assert_eq!(defaults.solo_pin_mode, DEFAULT_SOLO_PIN_MODE);
    assert!(
        !defaults.solo_pin_mode,
        "`Full Mode in Solo Pin Mode` starts off: the new hand-invoked pin behaviour is the single-page preview"
    );
    assert!(defaults.pinned_document_starts_full());

    for mode in [
        PreviewMode::Both,
        PreviewMode::HoverPromotion,
        PreviewMode::HoverOnly,
        PreviewMode::PinOnly,
    ] {
        for target in [
            ToggleKeyTarget::HoverOnly,
            ToggleKeyTarget::Both,
            ToggleKeyTarget::PinOnly,
        ] {
            for preview_enabled in [false, true] {
                for pin_enabled in [false, true] {
                    let config = AppConfig {
                        preview_mode: mode,
                        toggle_key_target: target,
                        preview_enabled,
                        pin_enabled,
                        ..AppConfig::default()
                    };
                    let solo = !config.hover_gate_allows() && config.cold_pin_gate_allows();
                    assert_eq!(
                        config.only_a_hand_invoked_pin_is_available(),
                        solo,
                        "solo pin mode for {mode:?}/{target:?} hover={preview_enabled} pin={pin_enabled}"
                    );
                    assert_eq!(
                        config.pinned_document_starts_full(),
                        !solo,
                        "a fresh document pin starts whole outside solo pin mode, and as the page in it {mode:?}/{target:?} hover={preview_enabled} pin={pin_enabled}"
                    );
                    let on = AppConfig {
                        solo_pin_mode: true,
                        ..config.clone()
                    };
                    assert!(
                        on.pinned_document_starts_full(),
                        "with Full Mode in Solo Pin Mode on, Full Mode decides it again {mode:?}/{target:?} hover={preview_enabled} pin={pin_enabled}"
                    );
                    let full_off = AppConfig {
                        pdf_full_mode: false,
                        ..config
                    };
                    assert!(
                        !full_off.pinned_document_starts_full(),
                        "Full Mode off starts every fresh document pin as the page {mode:?}/{target:?} hover={preview_enabled} pin={pin_enabled}"
                    );
                }
            }
        }
    }

    // Tray's two solo pin modes: `Both` with hover gate off + pin gate on, and `PinOnly` with
    // pin gate on.
    let both_hover_off = AppConfig {
        preview_mode: PreviewMode::Both,
        preview_enabled: false,
        pin_enabled: true,
        ..AppConfig::default()
    };
    assert!(both_hover_off.only_a_hand_invoked_pin_is_available());
    assert!(!both_hover_off.pinned_document_starts_full());
    let pin_only = AppConfig {
        preview_mode: PreviewMode::PinOnly,
        pin_enabled: true,
        ..AppConfig::default()
    };
    assert!(pin_only.only_a_hand_invoked_pin_is_available());
    assert!(!pin_only.pinned_document_starts_full());

    // `HoverPromotion` has no cold pin (`allows_cold_pin` false), so it is not a solo pin mode
    // even with hover gate off and pin gate on.
    let promotion_hover_off = AppConfig {
        preview_mode: PreviewMode::HoverPromotion,
        preview_enabled: false,
        pin_enabled: true,
        ..AppConfig::default()
    };
    assert!(!promotion_hover_off.only_a_hand_invoked_pin_is_available());

    // Round-trips `solo_pin_mode` through `to_ini`/`read_file`.
    let config = AppConfig {
        solo_pin_mode: true,
        ..AppConfig::default()
    };
    let text = ordered_text(&config.to_ini());
    let mut read_back = Ini::new();
    read_back.read(text).expect("valid ini");
    assert_eq!(
        read_back.get(CONFIG_SECTION, "solo_pin_mode"),
        Some("true".to_string())
    );
    let read_back = read_file(&mut read_back);
    assert!(read_back.solo_pin_mode);
}

/// Stranded pin gate: `Both` + `HoverOnly` toggle target + `pin_enabled = false`.
/// CONTRACT: `pin_gate_is_stranded()` is true only in that combination (toggle key cannot
/// reach the pin gate; no tray row toggles it). `repair_stranded_pin_gate()` sets only
/// `pin_enabled = true` and returns true; every other state is untouched (returns false).
#[test]
fn a_stranded_pin_gate_is_recognized_and_restored() {
    for preview_enabled in [true, false] {
        let mut stranded = AppConfig {
            preview_mode: PreviewMode::Both,
            toggle_key_target: ToggleKeyTarget::HoverOnly,
            preview_enabled,
            pin_enabled: false,
            ..AppConfig::default()
        };
        assert!(stranded.pin_gate_is_stranded());
        assert!(stranded.repair_stranded_pin_gate());
        assert!(stranded.pin_enabled, "the pin gate is restored");
        assert_eq!(
            stranded.preview_enabled, preview_enabled,
            "and the hover gate keeps the state it had"
        );
        assert!(!stranded.pin_gate_is_stranded());
        assert!(!stranded.repair_stranded_pin_gate());
    }

    let untouched = [
        AppConfig {
            preview_mode: PreviewMode::Both,
            toggle_key_target: ToggleKeyTarget::Both,
            pin_enabled: false,
            ..AppConfig::default()
        },
        AppConfig {
            preview_mode: PreviewMode::Both,
            toggle_key_target: ToggleKeyTarget::PinOnly,
            pin_enabled: false,
            ..AppConfig::default()
        },
        AppConfig {
            preview_mode: PreviewMode::HoverOnly,
            toggle_key_target: ToggleKeyTarget::HoverOnly,
            pin_enabled: false,
            ..AppConfig::default()
        },
        AppConfig {
            preview_mode: PreviewMode::HoverPromotion,
            toggle_key_target: ToggleKeyTarget::HoverOnly,
            pin_enabled: false,
            ..AppConfig::default()
        },
        AppConfig {
            preview_mode: PreviewMode::PinOnly,
            toggle_key_target: ToggleKeyTarget::HoverOnly,
            pin_enabled: false,
            ..AppConfig::default()
        },
        AppConfig {
            preview_mode: PreviewMode::Both,
            toggle_key_target: ToggleKeyTarget::HoverOnly,
            pin_enabled: true,
            ..AppConfig::default()
        },
    ];
    for before in untouched {
        let mut config = before.clone();
        assert!(!config.pin_gate_is_stranded(), "not stranded: {before:?}");
        assert!(!config.repair_stranded_pin_gate());
        assert_eq!(
            config.pin_enabled, before.pin_enabled,
            "a legitimate state keeps its pin gate: {before:?}"
        );
        assert_eq!(config.preview_enabled, before.preview_enabled);
    }
}

/// Collapsed pins pause video and sound through two independent keys.
/// CONTRACT: `pin_pause_video` (video) and `pin_pause_audio` (sound) both default `true`
/// (`DEFAULT_PIN_PAUSE_VIDEO` / `DEFAULT_PIN_PAUSE_AUDIO`); missing key keeps default; setting
/// one does not move the other.
#[test]
fn a_collapsed_pin_holds_what_it_plays_by_each_kinds_own_switch() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "pin_pause_video", Some("false".to_string()));
    ini.set(CONFIG_SECTION, "pin_pause_audio", Some("true".to_string()));

    let config = read_file(&mut ini);
    assert!(!config.pin_pause_video);
    assert!(config.pin_pause_audio);

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));

    let config = read_file(&mut older);
    assert_eq!(
        config.pin_pause_video, DEFAULT_PIN_PAUSE_VIDEO,
        "a file written before the switch existed holds a film the way a fresh one does"
    );
    assert_eq!(
        config.pin_pause_audio, DEFAULT_PIN_PAUSE_AUDIO,
        "and a sound the same way"
    );
}

/// `dds_background` offers only `Black` and `White`.
/// CONTRACT: `sanitize_dds_background` maps `Transparent` and `Checkerboard` to
/// `DEFAULT_DDS_BACKGROUND` (`White`), so a stale file holds an offered value.
/// XREF: `src/readers/dds_image.rs` (texture alpha may be mask/height/roughness, not
/// transparency).
#[test]
fn a_textures_backdrop_is_one_of_the_two_it_is_offered() {
    for kept in [TransparentBackground::Black, TransparentBackground::White] {
        assert_eq!(sanitize_dds_background(kept), kept, "`{kept:?}` is offered");
    }

    for dropped in [
        TransparentBackground::Transparent,
        TransparentBackground::Checkerboard,
    ] {
        assert_eq!(
            sanitize_dds_background(dropped),
            DEFAULT_DDS_BACKGROUND,
            "`{dropped:?}` is not a backdrop a texture is offered"
        );
    }

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "dds_background",
        Some("checkerboard".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(config.dds_background, DEFAULT_DDS_BACKGROUND);
}

/// `html_background` offers three backdrops, never transparency.
/// CONTRACT: `White`, `Black`, `Checkerboard` kept; `sanitize_html_background` maps
/// `Transparent` to `DEFAULT_HTML_BACKGROUND` (`White`).
#[test]
fn a_pages_backdrop_is_one_of_the_three_it_is_offered() {
    for kept in [
        TransparentBackground::White,
        TransparentBackground::Black,
        TransparentBackground::Checkerboard,
    ] {
        assert_eq!(
            sanitize_html_background(kept),
            kept,
            "`{kept:?}` is offered"
        );
    }

    assert_eq!(
        sanitize_html_background(TransparentBackground::Transparent),
        DEFAULT_HTML_BACKGROUND,
        "transparency is not a backdrop a page is offered"
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "html_background",
        Some("transparent".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(config.html_background, DEFAULT_HTML_BACKGROUND);
}

/// `zoom_background` is the band on a zoomed-out pinned picture.
/// CONTRACT: own key, default `Black` (`DEFAULT_ZOOM_BACKGROUND`); `image_background` is read
/// for pictures only; `sanitize_zoom_background` maps `Transparent` to
/// `DEFAULT_ZOOM_BACKGROUND` (band must be filled: layered window hit-test reads pixels).
#[test]
fn a_zoomed_pictures_band_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "image_background",
        Some("checkerboard".to_string()),
    );

    assert_eq!(
        read_file(&mut ini).zoom_background,
        DEFAULT_ZOOM_BACKGROUND,
        "a file that says nothing about it leaves it where it starts"
    );

    ini.set(CONFIG_SECTION, "zoom_background", Some("white".to_string()));
    let config = read_file(&mut ini);

    assert_eq!(config.zoom_background, TransparentBackground::White);
    assert_eq!(
        config.image_background,
        TransparentBackground::Checkerboard,
        "and the picture's own backdrop is read from the key of its own"
    );

    // Band is filled, not looked through: layered-window hit-test reads pixel shape, so
    // `Transparent` is not offered and `sanitize_zoom_background` maps it to
    // `DEFAULT_ZOOM_BACKGROUND` (`Black`).
    ini.set(
        CONFIG_SECTION,
        "zoom_background",
        Some("transparent".to_string()),
    );
    assert_eq!(read_file(&mut ini).zoom_background, DEFAULT_ZOOM_BACKGROUND);
}

/// `html_background` is read only for HTML pages.
/// CONTRACT: `image_background` is read for pictures only; absent `html_background` keeps
/// `DEFAULT_HTML_BACKGROUND` (`White`).
#[test]
fn a_pages_backdrop_is_read_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "image_background",
        Some("checkerboard".to_string()),
    );
    ini.set(CONFIG_SECTION, "html_background", Some("black".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.html_background, TransparentBackground::Black);

    // Empty file keeps `DEFAULT_HTML_BACKGROUND` (`White`).
    let ini = Ini::new();

    let mut config = AppConfig::default();
    config.apply_ini(&ini);
    assert_eq!(config.html_background, DEFAULT_HTML_BACKGROUND);
}

/// `pin_info_mode` chooses how much a pin caption shows.
/// CONTRACT: `PinInfoMode` (`filename_only`, `standard` default = `DEFAULT_PIN_INFO_MODE`,
/// `verbose`); missing or unrecognised keeps default `Standard`.
#[test]
fn reads_how_much_a_pin_caption_says_from_its_own_key() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "pin_info_mode", Some("verbose".to_string()));
    assert_eq!(read_file(&mut ini).pin_info_mode, PinInfoMode::Verbose);

    ini.set(
        CONFIG_SECTION,
        "pin_info_mode",
        Some("filename_only".to_string()),
    );
    assert_eq!(read_file(&mut ini).pin_info_mode, PinInfoMode::FilenameOnly);

    let mut unknown = Ini::new();
    unknown.set(CONFIG_SECTION, "pin_info_mode", Some("loud".to_string()));
    assert_eq!(
        read_file(&mut unknown).pin_info_mode,
        DEFAULT_PIN_INFO_MODE,
        "a value the app cannot read is answered with the standard set rather than guessed at"
    );

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));
    assert_eq!(
        read_file(&mut older).pin_info_mode,
        DEFAULT_PIN_INFO_MODE,
        "a file written before the setting existed says the standard set"
    );
    assert_eq!(DEFAULT_PIN_INFO_MODE, PinInfoMode::Standard);
}

/// Hover chrome/verbosity settings, each read from its own key.
/// CONTRACT: defaults `hover_info_mode` = `DEFAULT_HOVER_INFO_MODE` (`Standard`),
/// `hover_chrome_bar` = `DEFAULT_HOVER_CHROME_BAR` (`None`), `hover_info_panel_position` =
/// `DEFAULT_INFO_PANEL_POSITION` (`Best`), `hover_info_panel_horizontal` =
/// `DEFAULT_INFO_PANEL_HORIZONTAL` (`SingleLine`), `hover_info_panel_vertical` =
/// `DEFAULT_INFO_PANEL_VERTICAL` (`OneColumn`; `SingleLine` coerced via
/// `InfoPanelMode::for_vertical`), `hover_info_panel_persist_in_pin_mode` =
/// `DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE` (`false`), `hover_chrome_transparency`
/// (hand-edited only, UNIT: percent 0..=100, default `25`, clamped by
/// `sanitize_hover_chrome_transparency`). Missing/unrecognised keeps defaults; legacy
/// `Preview Footer` mode names in `hover_chrome_bar` open as `InfoPanel` with that mode
/// horizontal and `for_vertical()` vertical.
#[test]
fn reads_hover_information_from_its_own_keys() {
    assert_eq!(DEFAULT_HOVER_INFO_MODE, HoverInfoMode::Standard);
    assert_eq!(DEFAULT_HOVER_CHROME_BAR, HoverChromeBar::None);
    assert_eq!(DEFAULT_HOVER_CHROME_TRANSPARENCY, 25);
    assert_eq!(DEFAULT_INFO_PANEL_POSITION, InfoPanelPosition::Best);
    assert_eq!(DEFAULT_INFO_PANEL_HORIZONTAL, InfoPanelMode::SingleLine);
    assert_eq!(DEFAULT_INFO_PANEL_VERTICAL, InfoPanelMode::OneColumn);

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "hover_info_mode",
        Some("verbose".to_string()),
    );
    assert_eq!(read_file(&mut ini).hover_info_mode, HoverInfoMode::Verbose);

    ini.set(
        CONFIG_SECTION,
        "hover_info_mode",
        Some("extremely_detailed".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).hover_info_mode,
        HoverInfoMode::ExtremelyDetailed
    );

    ini.set(
        CONFIG_SECTION,
        "hover_chrome_bar",
        Some("chrome_bar".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).hover_chrome_bar,
        HoverChromeBar::ChromeBar
    );

    ini.set(CONFIG_SECTION, "hover_chrome_bar", Some("none".to_string()));
    assert_eq!(read_file(&mut ini).hover_chrome_bar, HoverChromeBar::None);

    ini.set(
        CONFIG_SECTION,
        "hover_chrome_bar",
        Some("info_panel".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).hover_chrome_bar,
        HoverChromeBar::InfoPanel
    );

    for mode in InfoPanelMode::ALL {
        ini.set(
            CONFIG_SECTION,
            "hover_info_panel_horizontal",
            Some(mode.as_str().to_string()),
        );
        assert_eq!(
            read_file(&mut ini).hover_info_panel_horizontal,
            mode,
            "{} read back as its horizontal mode",
            mode.as_str()
        );
    }
    for mode in InfoPanelMode::VERTICAL {
        ini.set(
            CONFIG_SECTION,
            "hover_info_panel_vertical",
            Some(mode.as_str().to_string()),
        );
        assert_eq!(
            read_file(&mut ini).hover_info_panel_vertical,
            mode,
            "{} read back as its vertical mode",
            mode.as_str()
        );
    }
    ini.set(
        CONFIG_SECTION,
        "hover_info_panel_vertical",
        Some("single_line".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).hover_info_panel_vertical,
        InfoPanelMode::OneColumn,
        "the vertical side no longer lists Single Line, so it settles to one column"
    );

    for position in InfoPanelPosition::ALL {
        ini.set(
            CONFIG_SECTION,
            "hover_info_panel_position",
            Some(position.as_str().to_string()),
        );
        assert_eq!(
            read_file(&mut ini).hover_info_panel_position,
            position,
            "{} read back as its position",
            position.as_str()
        );
    }

    ini.set(
        CONFIG_SECTION,
        "hover_info_panel_persist_in_pin_mode",
        Some("true".to_string()),
    );
    assert!(read_file(&mut ini).hover_info_panel_persist_in_pin_mode);
    ini.set(
        CONFIG_SECTION,
        "hover_info_panel_persist_in_pin_mode",
        Some("false".to_string()),
    );
    assert!(!read_file(&mut ini).hover_info_panel_persist_in_pin_mode);

    // Legacy `Preview Footer` mode names in `hover_chrome_bar` open as `InfoPanel`:
    // `hover_info_panel_horizontal = mode`, `hover_info_panel_vertical = mode.for_vertical()`
    // (`single_line` -> `one_column`).
    let mut legacy_ini = Ini::new();
    legacy_ini.set(
        CONFIG_SECTION,
        "hover_chrome_bar",
        Some("preview_footer_three_columns".to_string()),
    );
    let legacy = read_file(&mut legacy_ini);
    assert_eq!(legacy.hover_chrome_bar, HoverChromeBar::InfoPanel);
    assert_eq!(
        legacy.hover_info_panel_horizontal,
        InfoPanelMode::ThreeColumns
    );
    assert_eq!(
        legacy.hover_info_panel_vertical,
        InfoPanelMode::ThreeColumns
    );
    legacy_ini.set(
        CONFIG_SECTION,
        "hover_chrome_bar",
        Some("preview_footer_single_line".to_string()),
    );
    let legacy_single = read_file(&mut legacy_ini);
    assert_eq!(
        legacy_single.hover_info_panel_horizontal,
        InfoPanelMode::SingleLine
    );
    assert_eq!(
        legacy_single.hover_info_panel_vertical,
        InfoPanelMode::OneColumn,
        "the legacy single line settles to the vertical side's first arrangement"
    );

    ini.set(
        CONFIG_SECTION,
        "hover_chrome_transparency",
        Some("70".to_string()),
    );
    assert_eq!(read_file(&mut ini).hover_chrome_transparency, 70);

    ini.set(
        CONFIG_SECTION,
        "hover_chrome_transparency",
        Some("150".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).hover_chrome_transparency,
        100,
        "a transparency past the whole is bounded to it"
    );

    let mut unknown = Ini::new();
    unknown.set(CONFIG_SECTION, "hover_info_mode", Some("loud".to_string()));
    unknown.set(CONFIG_SECTION, "hover_chrome_bar", Some("huge".to_string()));
    unknown.set(
        CONFIG_SECTION,
        "hover_info_panel_position",
        Some("diagonal".to_string()),
    );
    unknown.set(
        CONFIG_SECTION,
        "hover_info_panel_horizontal",
        Some("many".to_string()),
    );
    unknown.set(
        CONFIG_SECTION,
        "hover_info_panel_vertical",
        Some("many".to_string()),
    );
    let config = read_file(&mut unknown);
    assert_eq!(config.hover_info_mode, DEFAULT_HOVER_INFO_MODE);
    assert_eq!(config.hover_chrome_bar, DEFAULT_HOVER_CHROME_BAR);
    assert_eq!(
        config.hover_info_panel_position,
        DEFAULT_INFO_PANEL_POSITION
    );
    assert_eq!(
        config.hover_info_panel_horizontal,
        DEFAULT_INFO_PANEL_HORIZONTAL
    );
    assert_eq!(
        config.hover_info_panel_vertical,
        DEFAULT_INFO_PANEL_VERTICAL
    );
    assert_eq!(
        config.hover_info_panel_persist_in_pin_mode,
        DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE
    );

    let mut older = Ini::new();
    older.set(CONFIG_SECTION, "pin_key", Some("space".to_string()));
    let config = read_file(&mut older);
    assert_eq!(config.hover_info_mode, DEFAULT_HOVER_INFO_MODE);
    assert_eq!(config.hover_chrome_bar, DEFAULT_HOVER_CHROME_BAR);
    assert_eq!(
        config.hover_chrome_transparency,
        DEFAULT_HOVER_CHROME_TRANSPARENCY
    );
    assert_eq!(
        config.hover_info_panel_position,
        DEFAULT_INFO_PANEL_POSITION
    );
    assert_eq!(
        config.hover_info_panel_horizontal,
        DEFAULT_INFO_PANEL_HORIZONTAL
    );
    assert_eq!(
        config.hover_info_panel_vertical,
        DEFAULT_INFO_PANEL_VERTICAL
    );
}

#[test]
fn the_hover_information_settings_survive_a_write_and_a_read() {
    let config = AppConfig {
        hover_info_mode: HoverInfoMode::ExtremelyDetailed,
        hover_chrome_bar: HoverChromeBar::InfoPanel,
        hover_info_panel_position: InfoPanelPosition::Bottom,
        hover_info_panel_horizontal: InfoPanelMode::TwoColumns,
        hover_info_panel_vertical: InfoPanelMode::ThreeColumns,
        hover_info_panel_persist_in_pin_mode: true,
        hover_chrome_transparency: 60,
        ..AppConfig::default()
    };

    let written = ordered_text(&config.to_ini());
    assert!(written.contains("hover_info_mode=extremely_detailed"));
    assert!(written.contains("hover_chrome_bar=info_panel"));
    assert!(written.contains("hover_info_panel_position=bottom"));
    assert!(written.contains("hover_info_panel_horizontal=two_columns"));
    assert!(written.contains("hover_info_panel_vertical=three_columns"));
    assert!(written.contains("hover_info_panel_persist_in_pin_mode=true"));
    assert!(written.contains("hover_chrome_transparency=60"));
    assert!(
        written
            .find(
                "; Scaling
"
            )
            .unwrap()
            < written
                .find(
                    "; Information
"
                )
                .unwrap()
            && written
                .find(
                    "; Information
"
                )
                .unwrap()
                < written
                    .find(
                        "; Background
"
                    )
                    .unwrap(),
        "the settings sit under Information between Scaling and Background"
    );

    let mut read_back = Ini::new();
    read_back
        .read(written)
        .expect("a file this app wrote is one it can read");
    let config = read_file(&mut read_back);
    assert_eq!(config.hover_info_mode, HoverInfoMode::ExtremelyDetailed);
    assert_eq!(config.hover_chrome_bar, HoverChromeBar::InfoPanel);
    assert_eq!(config.hover_info_panel_position, InfoPanelPosition::Bottom);
    assert_eq!(
        config.hover_info_panel_horizontal,
        InfoPanelMode::TwoColumns
    );
    assert_eq!(
        config.hover_info_panel_vertical,
        InfoPanelMode::ThreeColumns
    );
    assert!(config.hover_info_panel_persist_in_pin_mode);
    assert_eq!(config.hover_chrome_transparency, 60);
}

#[test]
fn the_pin_info_setting_survives_a_write_and_a_read() {
    let config = AppConfig {
        pin_info_mode: PinInfoMode::Verbose,
        ..AppConfig::default()
    };

    let mut written = Ini::new();
    let _ = written.read(ordered_text(&config.to_ini()));
    assert_eq!(
        written.get(CONFIG_SECTION, "pin_info_mode"),
        Some("verbose".to_string())
    );

    let mut read_back = Ini::new();
    read_back
        .read(ordered_text(&config.to_ini()))
        .expect("a file this app wrote is one it can read");
    assert_eq!(
        read_file(&mut read_back).pin_info_mode,
        PinInfoMode::Verbose
    );
}

/// Every `Info Panel` mode and position round-trips; legacy `Preview Footer` spellings parse.
/// CONTRACT: `InfoPanelMode::ALL` and `InfoPanelPosition::ALL` round-trip via
/// `as_str`/`from_str` and `to_ini`/`read_file`; vertical writes/reads `mode.for_vertical()`
/// (`InfoPanelMode::VERTICAL` excludes `SingleLine`); `preview_footer_*` spellings still
/// parse; `HoverChromeBar::InfoPanel.as_str()` == `"info_panel"`.
#[test]
fn every_info_panel_mode_and_position_survives_a_write_and_a_read() {
    assert!(!InfoPanelMode::VERTICAL.contains(&InfoPanelMode::SingleLine));
    for mode in InfoPanelMode::ALL {
        assert_eq!(InfoPanelMode::from_str(mode.as_str()), Some(mode));
        let vertical = mode.for_vertical();
        let config = AppConfig {
            hover_chrome_bar: HoverChromeBar::InfoPanel,
            hover_info_panel_horizontal: mode,
            hover_info_panel_vertical: mode,
            ..AppConfig::default()
        };
        let written = ordered_text(&config.to_ini());
        assert!(
            written.contains(&format!("hover_info_panel_horizontal={}", mode.as_str())),
            "the written file names {} horizontally",
            mode.as_str()
        );
        assert!(
            written.contains(&format!("hover_info_panel_vertical={}", vertical.as_str())),
            "the written file names {} vertically",
            vertical.as_str()
        );
        let mut ini = Ini::new();
        ini.read(written).expect("a written file reads back");
        let read = read_file(&mut ini);
        assert_eq!(read.hover_chrome_bar, HoverChromeBar::InfoPanel);
        assert_eq!(read.hover_info_panel_horizontal, mode);
        assert_eq!(read.hover_info_panel_vertical, vertical);
    }

    for position in InfoPanelPosition::ALL {
        assert_eq!(
            InfoPanelPosition::from_str(position.as_str()),
            Some(position)
        );
        let config = AppConfig {
            hover_chrome_bar: HoverChromeBar::InfoPanel,
            hover_info_panel_position: position,
            ..AppConfig::default()
        };
        let written = ordered_text(&config.to_ini());
        assert!(
            written.contains(&format!("hover_info_panel_position={}", position.as_str())),
            "the written file names {}",
            position.as_str()
        );
        let mut ini = Ini::new();
        ini.read(written).expect("a written file reads back");
        assert_eq!(read_file(&mut ini).hover_info_panel_position, position);
    }

    // Legacy `preview_footer_*` spellings still parse; `InfoPanel` writes `"info_panel"`.
    for (legacy, mode) in [
        ("preview_footer_single_line", InfoPanelMode::SingleLine),
        ("preview_footer_two_columns", InfoPanelMode::TwoColumns),
        ("preview_footer_five_columns", InfoPanelMode::FiveColumns),
    ] {
        assert_eq!(InfoPanelMode::from_str(legacy), Some(mode));
    }
    assert_eq!(HoverChromeBar::InfoPanel.as_str(), "info_panel");
    assert_eq!(
        HoverChromeBar::from_str("info_panel"),
        Some(HoverChromeBar::InfoPanel)
    );
    assert!(HoverChromeBar::InfoPanel.is_info_panel());
    assert!(!HoverChromeBar::ChromeBar.is_info_panel());
    assert!(!HoverChromeBar::ChromeBarTransparent.is_info_panel());
    assert!(!HoverChromeBar::None.is_info_panel());
}
