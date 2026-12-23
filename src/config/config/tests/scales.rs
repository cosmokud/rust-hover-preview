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

/// The name-only way of avoiding is what the app does unless it is told otherwise,
/// so a configuration that says nothing about it keeps a preview off the name.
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

/// `Away` is the one value the engine's own clock does not answer: what bounds it is the away
/// timer, the time since the run's last hover, preview or pin activity, so it expires once that
/// has run out and not before — however long the engine itself has been sitting there.
#[test]
fn away_expires_on_the_away_timer_and_not_on_the_engines_clock() {
    use crate::app::afk;
    use crate::app::seam;
    use crate::CONFIG;

    // The activity clock and the published answer are one set for the whole process, as is the
    // room the preview tests take while they read it.
    let _room = crate::ui::preview_window::tests::the_room_to_itself();
    let year = Duration::from_secs(365 * 24 * 60 * 60);

    let timer = CONFIG
        .lock()
        .map(|config| config.afk_timer_seconds)
        .unwrap();
    if let Ok(mut config) = CONFIG.lock() {
        config.afk_timer_seconds = 60;
    }

    // A fresh run has recorded no activity, which answers as a user who is present.
    afk::reset_activity_for_test();
    assert!(!EngineIdle::Away.has_expired(year));

    // Activity just recorded is a user at the keyboard: the engine is kept however long it has stood.
    afk::note_activity();
    assert!(!EngineIdle::Away.has_expired(year));

    // Just inside the timer is still a user present; at the boundary it has run out.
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

    // A timer of nothing is away the moment any activity has been recorded.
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

/// **The away clock is the run's own last-activity fact**, which is what lets a process that saw
/// no hover agree with the one that did: a value another process wrote is the one `Away` follows,
/// and a value of zero — nothing recorded yet — is not an away run.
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

    // The fact is the run's own: writing it where another process would is the answer this one reads.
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

/// A file that says nothing about the band leaves it where a fresh installation starts,
/// like every other setting this build added.
#[test]
fn a_file_without_a_beat_hz_leaves_it_where_it_starts() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "audio_volume", Some("50".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.beat_hz, DEFAULT_BEAT_HZ);
}

/// A drawing is drawn at the whole room the display has unless the file says
/// otherwise — which is what the setting starts at, and what a fresh install
/// writes.
#[test]
fn a_drawings_scale_starts_at_the_whole_room() {
    let config = AppConfig::default();

    assert_eq!(config.vector_scale, PreviewScale::FitToScreen);
    assert_eq!(config.vector_scale.as_str(), "fit");
}

/// A page's scale is a setting of its own as well: a PDF, a document a page was drawn
/// for and a hand-edited picture scale are three answers to three questions, and one
/// of them changing leaves the others where they were.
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

    // The words a person would write are read for a page key the same way they are
    // for a document's, since it is the same value read against the same whole.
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

/// The same for a video: a video's scale is a setting of its own like the four
/// document scales beside it, so one key changing leaves the others where they were.
/// A picture and a video are drawn at the same share by default, which the two keys
/// keep apart rather than sharing.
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

/// A video's scale is a setting of its own: a file that says nothing about one leaves it
/// where a fresh installation starts, whatever the file says its pictures are drawn at —
/// one share is not an answer to the other's question.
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

/// And the same for an animation: a setting of its own beside the video and picture
/// scales, so one key changing leaves the others where they were — and a file that has
/// no key for it leaves it where a fresh installation starts, like the video's.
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

    // A file with no key for it leaves the setting where a fresh installation starts,
    // whatever share the file draws its pictures at.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("25".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.animated_scale, DEFAULT_ANIMATED_SCALE);

    let config = AppConfig::default();

    assert_eq!(config.animated_scale, DEFAULT_ANIMATED_SCALE);
}

/// A sound's card is a tenth of the display unless the file says otherwise:
/// the size the card was measured at across the files it was tried on, which
/// is what a fresh install writes and what the menu marks as the default.
#[test]
fn a_sounds_card_starts_at_a_tenth_of_the_display() {
    let config = AppConfig::default();

    assert_eq!(config.audio_scale, PreviewScale::Percent(10));
    assert_eq!(config.audio_scale, DEFAULT_AUDIO_SCALE);
    assert_eq!(config.audio_scale.as_str(), "10");
}

/// The card's scale is written the way a document scale is, so the words a
/// person would write by hand are the words it reads — and every share a card
/// can be given is one the setting keeps, so a choice made in the menu is
/// still the choice after a restart.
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

/// A hand-edited `config.ini` is read through the sound's own bounds: the
/// setting is a share of the display, so a `0` — a share of nothing — is the
/// share a fresh installation starts at, a percentage past the whole display is
/// the whole display rather than a card wider than one, and a value that names
/// no share at all is `None`, which leaves the setting where it is.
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

/// A sound's scale is a setting of its own, like the picture and video scales
/// beside it: one key changing leaves the others where they were, and a file
/// that has no key for it — one written before the kind had a scale of its
/// own — leaves it where a fresh installation starts.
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

    // The words a person would write are read for a sound's key the same way
    // they are for a document's, since it is the same value read against the
    // same whole.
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

    // A file with no key for it leaves the setting where a fresh installation
    // starts, whatever share the file draws its pictures at.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_scale", Some("25".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.preview_scale, PreviewScale::Percent(25));
    assert_eq!(config.audio_scale, DEFAULT_AUDIO_SCALE);

    let config = AppConfig::default();

    assert_eq!(config.audio_scale, DEFAULT_AUDIO_SCALE);
}

/// A page is drawn at the whole room the display has unless the file says
/// otherwise — which is what the two page scales start at, and what a fresh
/// install writes.
#[test]
fn a_pages_scale_starts_at_the_whole_room() {
    let config = AppConfig::default();

    assert_eq!(config.ebook_scale, PreviewScale::FitToScreen);
    assert_eq!(config.ebook_scale.as_str(), "fit");
    assert_eq!(config.document_scale, PreviewScale::FitToScreen);
    assert_eq!(config.document_scale.as_str(), "fit");
}

/// The scale is written the way the picture scale is, so the words a person
/// would write by hand are the words it reads: `fit`, a number, either with a
/// percent sign or without — and a reduced fit of the display, which is the
/// share the fit is reduced to, written around the word for the room it is a
/// share of.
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

/// A bitmap's reduced fit is a scale of its own — `screen 75`, the display's
/// fitted size reduced to a share of it — and the three bitmap settings read
/// it through the one cascade every scale is read by, so which of them a
/// `config.ini` key belongs to changes nothing. A plain number keeps meaning
/// a share of the file's own size, which is what it has always meant, and a
/// value that names no scale is not one.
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

/// A reduced fit is written back as the share it asks for, so a share picked
/// from the `By Screen` group of a bitmap's submenu is still the share after
/// a restart: what the file holds is the scale the setting is.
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

/// A specimen's scale is the fifth of them and a setting of its own like the four:
/// one key changing leaves the others where they were.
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

/// A design document's scale is the fifth of them and a setting of its own like the
/// four: it starts at the whole of the room, and one key changing leaves the others
/// where they were.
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

/// A model's scale is the sixth of them and a setting of its own like the five: a scene has
/// no size of its own to take a share of, so it starts at the whole of the room, and one key
/// changing leaves the others where they were.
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

/// Which face of a collection a specimen is of is a key of its own: a file that has never
/// named one previews the first face, one that names a face is read at it, and a number
/// outside the range the menu offers is brought back into it rather than kept.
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

    // A face and a specimen's scale are two keys: one does not move the other.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "font_scale", Some("25".to_string()));
    ini.set(CONFIG_SECTION, "ttc_face", Some("2".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(config.ttc_face, 2);
    assert_eq!(config.font_scale, PreviewScale::Percent(25));
}

/// A specimen is drawn at half the room the display has unless the file says otherwise:
/// the share an SVG document starts at, which is what a fresh install writes and what
/// the menu marks as the default.
#[test]
fn a_specimens_scale_starts_at_half_the_room() {
    let config = AppConfig::default();

    assert_eq!(config.font_scale, PreviewScale::Percent(50));
    assert_eq!(config.font_scale.as_str(), "50");
    assert_eq!(config.font_scale, DEFAULT_FONT_SCALE);
}

/// A specimen's backdrop is a key of its own: fonts are a kind of their own, so the setting
/// is read from its own name and from nothing else.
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

    // A file that says nothing about one leaves the setting where it starts, which for a
    // specimen is the page it is written on.
    let ini = Ini::new();

    let mut config = AppConfig::default();
    config.apply_ini(&ini);
    assert_eq!(config.font_background, DEFAULT_FONT_BACKGROUND);
}

/// A design document's backdrop is a key of its own for the reason a specimen's is:
/// the kind is one of its own, so the key a picture was written under is read for a
/// picture and leaves this one where it starts.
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

/// The two volumes are two settings, each read from its own key, and each reduced to what a
/// player may be handed: a file written before the kind existed has no key for a sound's
/// volume and plays at the level a fresh installation does.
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

/// Where a sound starts is read from its own key, the way a volume is: a file that has
/// never named it leaves the setting where this build starts, a file that names one of the
/// four is read as it, and a file that names something else is left at the default rather
/// than starting sounds somewhere no one asked for.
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

/// Where a *pinned* sound starts is a setting of its own, read from its own
/// key the way the hover's is — and it is a setting that starts at the
/// beginning rather than at where a sound was left: a pin is a sound the
/// user asked to hear, which is the one answer that does not have to be a
/// memory for.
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

    // What the menu writes is what the file reads back: every way of
    // starting a sound is one the setting keeps, so a choice made here is
    // still the choice after a restart.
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

    // The two settings are two answers to one question, so a file that names
    // one names it alone: the hover's is left where the file put it, and the
    // pin's where the file put that.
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

/// What a pinned sound does at the end of its file, and whether its forward steps shuffle,
/// are two of the pin's own keys: the end of file names pause, loop or continue, and the
/// shuffle is a yes-or-no one. Both are answers a fresh configuration already gives — a loop
/// at the end of a file, and the folder's own order beside it, which is what a pinned sound
/// did before there was a setting — so a file that names neither is a file a fresh one
/// answers, and a value the end-of-file key names that is none of the three is left where it
/// was rather than guessed at.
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

    // What the menu writes is what the file reads back: the end of file is a named choice and
    // the shuffle a yes-or-no one, so a choice made here is still the choice after a restart.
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

    // A file that still names one of the keys these replaced seeds the setting once, where the
    // name this build writes is absent — and is not written back, so the seeding happens once
    // (see `differs`). `to_next` was the file beside the sound, which is `Continue` with the
    // shuffle off; `shuffle` was a random one at the end of a file, which is `Continue` with
    // the shuffle switch turned on beside it.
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

    // The master switch of that era is the sound left where it ended, whatever the jump key
    // beside it said — and the walk it shuffled is still shuffled, because the switch never
    // governed a next press or the end of a file alike.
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

    // A file from the era of the retired shuffle/loop pair seeds the end of file once: a loop
    // left on is the sound beginning again, and a loop left off is the file beside it.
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

/// The hover's own loop and a film's end of file are the same two questions asked of the
/// film: the loop's key has been renamed once, and the name it had is read so that a file
/// written before the rename keeps its answer; the film's end of file is seeded from the
/// retired key it shares with the sound.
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

/// Which files a pin's own previous/next buttons step through is four keys of its own, one
/// per anchor, written under the names the tray's `Navigation` submenu shows:
/// `category` is the walk narrowed to the anchor's kind, and what a file that names
/// neither — or names nothing at all — is read as is each anchor's fresh default.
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

    // A file holding only the retired single key seeds all four with it, once.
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

/// The keys are written under the names they are read under, so the file a user edits by
/// hand is the file the app wrote: what comes back out of `save` is what went in, and the
/// heading table names them (see `every_setting_the_app_writes_is_one_the_table_names`).
/// The retired single key is read but never written back.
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

/// Where a pin put away by its own minimize goes is a setting of its own, read from its own
/// key: the round bubble left on the desktop, or the app's own button in the taskbar. A value
/// that names neither place — or a file written before the setting existed — is read as the
/// bubble, which is what this app has always done.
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

/// The key is written under the name it is read under, so a hand-edited file is the file the
/// app wrote.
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

/// What a pin does when it loses focus is a setting of its own, read from its own key: nothing
/// where the app starts — a file written before the row existed or a value naming neither answer
/// keeps every pin standing — and closing when the file says so.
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

/// The two `Affect Always On Top` switches: the `Shortcuts` one on where the app starts, so an
/// always-on-top pin is answered by the global pin key, and the `Out of Focus` one off, so an
/// always-on-top pin is left standing; a file written before the rows existed reads both defaults,
/// and each reads back what its own key says.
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

/// `Shared Across Windows` starts off, so a detached window keeps the answer it was detached
/// with, an older file without the key reads it off, and a true value round-trips under its own
/// key.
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

/// `Pin Mode → Shortcuts` offers three radio answers and starts at `In-Focus Only`: the mode
/// key and both older booleans default consistently, a file written before the mode key existed
/// reads its `pin_shortcuts_global_mode` switch into the mode (and one naming no shortcut key at
/// all reads the default), and every form round-trips.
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

/// The Preview Mode submenu's four answers and the toggle key's three targets, each from its
/// own key, with the mode the gate in front of both switches and the target naming what the
/// toggle key flips under it. A file written before either existed reads as `Both` and a hover
/// target — the run every older file was already having.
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

    // The mode is the gate in front: solo pin answers no hover whatever the toggle gate holds,
    // and a gate flipped off answers no either way round the mode.
    assert!(!read_back.hover_gate_allows() && read_back.pin_gate_allows());

    // Hover + promotion reads back under its own spelling, allows both gates — a hover may be
    // raised and promoted — but refuses the cold press: a pin there is only ever a hover that
    // was already alive (see `PreviewMode::allows_cold_pin`).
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
    // The toggle key's hover gate off leaves the pin gate standing — a pin already up stands
    // through it — while no hover can be raised for the pin key to promote.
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

/// `Document → Pin Mode → Full Mode in Solo Pin Mode` starts off, round-trips through the file, and only the
/// gate combinations where a hand-invoked cold pin is the only preview available are its solo pin
/// mode: `Pin Mode Only` with the pin gate on, or `Both` with the hover gate off and the pin gate
/// on. A fresh document pin starts whole exactly when `Full Mode` is on and either the run is not
/// such a solo pin mode or `Full Mode in Solo Pin Mode` is on.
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

    // The two solo pin modes the tray describes: Both with the hover gate off and the pin gate
    // standing, and Pin Mode Only with the pin gate standing.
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

    // Hover Preview + Promotion has no cold pin: with its hover gate off nothing at all can be
    // raised, so it is not a solo pin mode however its pin gate stands.
    let promotion_hover_off = AppConfig {
        preview_mode: PreviewMode::HoverPromotion,
        preview_enabled: false,
        pin_enabled: true,
        ..AppConfig::default()
    };
    assert!(!promotion_hover_off.only_a_hand_invoked_pin_is_available());

    // And the setting round-trips through the file.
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

/// The pin gate is stranded exactly under `Both` with the hover-only target and the pin gate
/// off: that target cannot turn the pin gate and has no tray row of its own. Repair restores
/// the pin gate alone, and every other state keeps its pin gate as it stood.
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

/// What a pin collapsed into its bubble does with what it is playing is two settings, each
/// read from its own key: a video behind one and a sound behind the other, so a file that
/// turns one off leaves the other where it was. Both hold what is playing unless the file
/// says otherwise, which is what the tray offers and what a file written before the two
/// switches existed is read as.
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

/// A texture is offered two backdrops of the four, which is what `dds_image` is written
/// against: the two that show what stands behind a preview are read as the white page the
/// setting starts at, so a file that still names one is not left holding a value the menu
/// beside it has no item for.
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

/// A page is offered three backdrops of the four, which is what `html_background` is
/// written against: everything but transparency, which is not something a page is drawn
/// over, so a file that still names it is read as the white page the setting starts at
/// rather than left holding a value the menu beside it has no item for.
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

/// The backdrop the band beside a zoomed picture is filled with is a key of its own for the reason a
/// specimen's is: it is a question about the *window* rather than about the file, so the key a picture
/// was written under is read for a picture and leaves this one where it starts — and the one backdrop a
/// band may not be filled with is read as the one it starts at.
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

    // A band beside a picture is filled rather than looked through: a layered window is hit-tested by
    // the shape of its pixels, so the one backdrop the menu has no item for is read as the one the
    // setting starts at (see `sanitize_zoom_background`).
    ini.set(
        CONFIG_SECTION,
        "zoom_background",
        Some("transparent".to_string()),
    );
    assert_eq!(read_file(&mut ini).zoom_background, DEFAULT_ZOOM_BACKGROUND);
}

/// A page's backdrop is a key of its own for the reason a specimen's is: the kind is one
/// of its own, so the key a picture was written under is read for a picture and leaves
/// this one where it starts.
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

    // A file that says nothing about one leaves the setting where it starts, which for a
    // page is the page it is written on.
    let ini = Ini::new();

    let mut config = AppConfig::default();
    config.apply_ini(&ini);
    assert_eq!(config.html_background, DEFAULT_HTML_BACKGROUND);
}

/// How much a pin's caption says after the file's name is a setting of its own, read from its own
/// key: `filename_only`, `standard` or `verbose`. A value that names none of them — or a file
/// written before the setting existed — is read as the standard set, which is where the app starts.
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

/// How much a hover's chrome bar says and what chrome it wears are settings of their own,
/// read from their own keys: `hover_info_mode`, `hover_chrome_bar`, the info panel's position
/// and per-orientation modes, and the hand-edited `hover_chrome_transparency`. A file written
/// before they existed starts at them.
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

    // A file written under the earlier `Preview Footer` name opens as the same panel on both
    // sides, rather than falling back to `None`.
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

/// Every `Info Panel` mode and position survives a write and a read, and the earlier
/// `Preview Footer` spellings still name their modes.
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

    // The earlier `Preview Footer` spellings still name their modes, and the chrome style
    // writes its own new name.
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
