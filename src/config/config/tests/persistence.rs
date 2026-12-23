use super::*;

/// The one budget where an older build had two — each engine had a cache of its own. A file
/// that still names either key is read once for the larger of the two, since one budget
/// replaces both, and neither line is written again.
#[test]
fn one_document_cache_replaces_the_two_budgets_an_older_file_names() {
    let older = |keys: &[(&str, &str)]| {
        let written = written_file();
        let mut ini = Ini::new();
        for (section, held) in written.get_map_ref() {
            for (key, value) in held {
                if key != "document_cache_mb" {
                    ini.set(section, key, value.clone());
                }
            }
        }
        for (key, value) in keys {
            ini.set(CONFIG_SECTION, key, Some((*value).to_string()));
        }

        ini
    };

    let mut config = AppConfig::default();
    config.apply_ini(&older(&[
        ("office_cache_mb", "1024"),
        ("libre_cache_mb", "32"),
    ]));
    assert_eq!(
        config.document_cache_mb, 1024,
        "the larger of the two budgets is the one a single cache is given"
    );

    let mut config = AppConfig::default();
    config.apply_ini(&older(&[("libre_cache_mb", "64")]));
    assert_eq!(
        config.document_cache_mb, 64,
        "and a file naming one of them alone is read as it stands"
    );
    assert!(
        config.differs(&older(&[("libre_cache_mb", "64")])),
        "a file naming a budget this build does not write is one to write again"
    );
}

/// A setting the file does not have is one the app has to write: the line was deleted, a
/// whole section was, or the setting is one this build has and the file was written before
/// it existed. A file that holds everything this build writes is one there is nothing to do.
#[test]
fn a_setting_the_file_does_not_have_is_a_reason_to_write_it() {
    let config = AppConfig::default();

    let mut partial = Ini::new();
    partial.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));

    assert!(
        config.differs(&partial),
        "a file holding one setting of fifty does not say what the app is using"
    );
    assert!(
        !config.differs(&written_file()),
        "a file holding every one of them is one to leave alone"
    );
}

/// The file is what this app writes and nothing else: a key of the user's own, or a section
/// of their own, is a difference like any other, and the write it asks for is what drops it.
/// The one thing this does not touch is a comment, which is not a key and is not compared.
#[test]
fn a_key_the_app_does_not_write_is_a_reason_to_write_it() {
    let mut ini = written_file();
    assert!(
        !AppConfig::default().differs(&ini),
        "a file holding what the app writes is one to leave alone"
    );

    ini.set(CONFIG_SECTION, "cat", Some("yes".to_string()));
    assert!(
        AppConfig::default().differs(&ini),
        "a key of the user's own is not a key the app writes"
    );

    let mut own_section = written_file();
    own_section.set("mine", "key", Some("yes".to_string()));
    assert!(
        AppConfig::default().differs(&own_section),
        "and neither is a section of their own"
    );
}

/// A value the app cannot read is one it does not keep, and a file holding one is a file to
/// write: what was written by hand — a tone map that is not one of them, a delay past the
/// ceiling, a face of a collection past the last one there is — is replaced by the value the
/// app is actually using, so the file says what the app does rather than what it could not
/// read.
#[test]
fn a_value_the_app_cannot_read_is_written_back_as_the_one_it_uses() {
    let mut ini = written_file();
    ini.set(
        CONFIG_SECTION,
        "hdr_tone_map",
        Some("reinharzzz".to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(
        config.hdr_tone_map, DEFAULT_HDR_TONE_MAP,
        "a curve that is not one of them leaves the setting where it starts"
    );
    assert!(
        config.differs(&ini),
        "and the file, which names no curve the app reads, is one to write"
    );

    // And the same for a value a setting reduces: a delay past its ceiling is read as the
    // ceiling, so a file asking for more than that is not one the app would write.
    let mut ini = written_file();
    ini.set(
        CONFIG_SECTION,
        "spinner_delay_ms",
        Some((MAX_SPINNER_DELAY_MS * 10).to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(config.spinner_delay_ms, MAX_SPINNER_DELAY_MS);
    assert!(config.differs(&ini));

    // A tick is reduced too, at both ends: below the system's own clock the number
    // asks for a wait nothing can honour, and past a second it says nothing that
    // turning previews off does not say better.
    let mut ini = written_file();
    ini.set(CONFIG_SECTION, "tick_ms", Some("0".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.tick_ms, MIN_TICK_MS,
        "a tick of nothing is the floor"
    );
    assert!(config.differs(&ini));
}

/// A file the app writes is a file it reads back as itself: reading the text `save` puts on
/// disk gives the same settings, and writing those out again gives the same text. This is
/// what the whole check rests on — a file that read back as something else would be written
/// on every read, the watcher would see that write as a change, and the app would spend the
/// rest of the run rewriting a file it had just written.
#[test]
fn a_file_the_app_wrote_is_one_it_reads_back_as_itself() {
    let config = AppConfig {
        theme: TextTheme::Dark,
        avoid_mode: AvoidMode::Details,
        hdr_tone_map: Curve::Aces,
        hdr_exposure: -2.5,
        decode_budget_gb: 0.5,
        animated_webp_budget_mb: 256,
        office_engine_idle: EngineIdle::Indefinite,
        beat_hz: BeatHz::Top(1200),
        webview_idle: EngineIdle::Seconds(60),
        webview_pdf_idle: EngineIdle::Seconds(30),
        audio_scale: PreviewScale::Percent(20),
        ebook_scale: PreviewScale::Percent(25),
        image_background: TransparentBackground::Transparent,
        text_scroll_far_edge_grace_pixels: 12.5,
        document_cache_mb: 1024,
        tick_ms: 47,
        trigger_key_affect_pin_mode: true,
        pin_always_on_top: false,
        pin_always_on_top_affect_detached_window: true,
        silent_auto_update: true,
        trigger_key: "ctrl+alt+f8".to_string(),
        pin_key: "ctrl+space,mouse3".to_string(),
        toggle_key: "ctrl+f9".to_string(),
        mpv_path: r"an-install\mpv.exe".to_string(),
        ..Default::default()
    };

    for config in [AppConfig::default(), config] {
        let written = ordered_text(&config.to_ini());

        let mut ini = Ini::new();
        ini.read(written.clone()).expect("a file this app wrote");

        let mut read_back = AppConfig::default();
        read_back.apply_ini(&ini);

        assert_eq!(
            ordered_text(&read_back.to_ini()),
            written,
            "the file is read back as the file it is"
        );
        assert!(
            !read_back.differs(&ini),
            "and it is a file there is nothing to write"
        );
    }
}

/// The repair runs on every read, so a file it has already been through has to come out of
/// it untouched: a file written every time it is read is a file whose mtime moves under the
/// watcher, and the app would keep reading its own write back for as long as it ran.
#[test]
fn a_file_the_repair_has_been_through_is_left_alone() {
    let mut ini = written_file();
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some(lists::IMAGE_EXTENSIONS_BEFORE_SVG.to_string()),
    );

    assert!(
        lists::repair_older_lists(&mut ini),
        "the file had a list of the app's own from before it grew"
    );

    let once = ordered_text(&ini);

    assert!(
        !lists::repair_older_lists(&mut ini),
        "the file it made is one there is nothing left to do to"
    );
    assert_eq!(
        ordered_text(&ini),
        once,
        "and it is the file it was left as"
    );
}

/// The cost of telling this app's own older lists from a user's by their entries, said out
/// loud: an entry taken out of a list comes back where what is left is exactly a list this
/// app shipped. `dds` is the entry to take out — the list without it is the one this app
/// shipped before it was added — while a list with anything else changed is the user's and
/// is kept, which the test above this one covers.
#[test]
fn an_entry_taken_out_of_a_list_can_come_back() {
    let mut ini = Ini::new();
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some(lists::sanitize_extension_list(lists::IMAGE_EXTENSIONS_BEFORE_DDS).join(",")),
    );

    let config = read_file(&mut ini);

    assert!(
        config.image_extensions.contains(&"dds".to_string()),
        "the list is read as this app's own older one, and `dds` is put back into it"
    );
}

/// A marker is answered once and gone with the answer: what it asks for is applied by the
/// load that finds it, so one left behind would be applied again on a later start, after
/// the user had set something of their own.
#[test]
fn a_reset_marker_is_taken_once_and_removed() {
    let folder = std::env::temp_dir().join("rust-hover-preview-marker-test");

    let _ = fs::remove_dir_all(&folder);
    fs::create_dir_all(&folder).unwrap();

    assert_eq!(
        take_reset_markers(&folder),
        (false, false),
        "an installation that left nothing has nothing to apply"
    );

    fs::write(folder.join("reset-settings.marker"), b"").unwrap();

    assert_eq!(take_reset_markers(&folder), (true, false));
    assert!(
        !folder.join("reset-settings.marker").exists(),
        "and the marker went with the answer"
    );
    assert_eq!(
        take_reset_markers(&folder),
        (false, false),
        "so the next start applies nothing"
    );

    fs::write(folder.join("reset-extensions.marker"), b"").unwrap();

    assert_eq!(take_reset_markers(&folder), (false, true));

    let _ = fs::remove_dir_all(&folder);
}

/// The picked mpv is the one setting that holds a path: it is written as it stands and read back
/// the same, and a value written with spaces around it is trimmed rather than kept. An empty one
/// is nobody's pick, which means the first install found (see `resolve_mpv`).
#[test]
fn the_picked_mpv_path_round_trips_through_the_file() {
    let config = AppConfig {
        mpv_path: r"an-install\mpv.exe".to_string(),
        ..Default::default()
    };

    let mut ini = Ini::new();
    ini.read(ordered_text(&config.to_ini()))
        .expect("a file this app wrote");

    let mut read_back = AppConfig::default();
    read_back.apply_ini(&ini);

    assert_eq!(
        read_back.mpv_path, config.mpv_path,
        "the path the file holds is the path the app read"
    );
    assert!(
        !read_back.differs(&ini),
        "and it is a file there is nothing to write"
    );

    let mut ini = written_file();
    ini.set(
        CONFIG_SECTION,
        "mpv_path",
        Some(r"   an-install\mpv.exe   ".to_string()),
    );

    assert_eq!(
        read_file(&mut ini).mpv_path,
        r"an-install\mpv.exe",
        "a value written with spaces around it is the path it names"
    );

    assert_eq!(
        AppConfig::default().mpv_path,
        DEFAULT_MPV_PATH,
        "nothing picked is an empty path, which is the first install"
    );
}

/// The picked FFmpeg folder is written as its `ffplay.exe` and read back the same, trimmed
/// the way the picked mpv is; an empty one is nobody's pick, which means the first
/// installation found.
#[test]
fn the_picked_ffmpeg_path_round_trips_through_the_file() {
    let config = AppConfig {
        ffmpeg_path: r"an-install\bin\ffplay.exe".to_string(),
        ..Default::default()
    };

    let mut ini = Ini::new();
    ini.read(ordered_text(&config.to_ini()))
        .expect("a file this app wrote");

    let mut read_back = AppConfig::default();
    read_back.apply_ini(&ini);

    assert_eq!(
        read_back.ffmpeg_path, config.ffmpeg_path,
        "the path the file holds is the path the app read"
    );
    assert!(
        !read_back.differs(&ini),
        "and it is a file there is nothing to write"
    );

    let mut ini = written_file();
    ini.set(
        CONFIG_SECTION,
        "ffmpeg_path",
        Some(r"   an-install\bin\ffplay.exe   ".to_string()),
    );

    assert_eq!(
        read_file(&mut ini).ffmpeg_path,
        r"an-install\bin\ffplay.exe",
        "a value written with spaces around it is the path it names"
    );

    assert_eq!(
        AppConfig::default().ffmpeg_path,
        DEFAULT_FFMPEG_PATH,
        "nothing picked is an empty path, which is the first installation"
    );
}

/// The machine's own configuration file is one file, and the tests that reach it reach it
/// one at a time — the turn is the folder of a test's own (`ConfigFolderOfItsOwn`).
///
/// A test's turn at the file is a folder of the test's own holding it, taken away when the
/// guard is dropped: the app reaches the file by its own path (`config_path`), and a test
/// build's own path is the folder of the test's rather than the machine's — a run of the app
/// watches the machine's file every second and takes what it finds there, so a test that
/// wrote it would change what that run had (see `ConfigFolderOfItsOwn`).
pub(super) struct ConfigFileAsItWas {
    _folder: ConfigFolderOfItsOwn,
    pub(super) path: std::path::PathBuf,
}

impl ConfigFileAsItWas {
    pub(super) fn take() -> Self {
        let folder = ConfigFolderOfItsOwn::take();
        let path = folder.config_file();
        Self {
            _folder: folder,
            path,
        }
    }
}

/// What the app can read a file as: the settings section with a setting in it is what makes a
/// file one of this app's, and a file without one is not read as a configuration at all.
#[test]
fn a_file_with_no_setting_of_its_own_is_not_one_this_app_reads() {
    assert!(read_ini("").is_none(), "a zero-length file says nothing");
    assert!(
        read_ini("[settings]\n").is_none(),
        "and neither does a settings section holding nothing in it"
    );
    assert!(
        read_ini("[image]\nextensions=png\n").is_none(),
        "nor one holding only the lists"
    );
    assert!(
        read_ini("nonsense\n").is_none(),
        "nor one that is not this app's shape at all"
    );
    assert!(
        read_ini("[settings]\naudio_loop=false\n").is_some(),
        "a setting in the settings section is what the app reads"
    );
}

/// A zero-length file is what a write cut short leaves behind — the process ended while it
/// was happening, which is what a build does to a running copy so it can link over its
/// binary. It is a file with nothing in it to read, and both reads of the file say exactly
/// that: neither the start nor the watcher's own read writes the defaults of a fresh
/// installation over it, which is what used to put every setting back where the app starts.
#[test]
fn a_zero_length_file_is_not_written_over_by_either_read() {
    let file = ConfigFileAsItWas::take();
    fs::write(&file.path, b"").expect("the zero-length file");

    let loaded = AppConfig::load();
    assert_eq!(
        fs::read_to_string(&file.path).expect("the file where it was"),
        "",
        "the start wrote nothing over a file it could not read"
    );
    assert_eq!(
        loaded.pin_mode_audio_end_of_file, DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
        "and the configuration holds where this build starts rather than a value the file does not say"
    );

    let mut watched = AppConfig::default();
    watched.reload_from_disk();
    assert_eq!(
        fs::read_to_string(&file.path).expect("the file where it was"),
        "",
        "and neither did the watcher's read of the same file"
    );
}

/// A save puts the whole of what the app holds on disk, and leaves nothing of its own beside
/// the file: the text is written under a name of its own and moved over the file, so what is
/// under the app's own name is the whole text or the file that was there.
#[test]
fn a_save_leaves_the_whole_text_on_disk_and_no_copy_of_it_beside() {
    let file = ConfigFileAsItWas::take();

    let config = AppConfig {
        pin_mode_audio_end_of_file: PinEndOfFile::Continue,
        ..Default::default()
    };
    config.save();

    assert_eq!(
        fs::read_to_string(&file.path).expect("the file a save writes"),
        ordered_text(&config.to_ini()),
        "the whole of what the app holds is on disk"
    );
    assert!(
        !file.path.with_extension("ini.new").exists(),
        "and the copy it was written beside is gone"
    );
}

/// A file carrying the stranded pin gate — `Both` with the hover-only target and the pin gate
/// off — is repaired on the start that reads it, and the file is written with the pin gate back
/// on; the hover gate keeps whatever it said.
#[test]
fn a_start_restores_a_stranded_pin_gate_and_writes_it_back() {
    for preview_enabled in [true, false] {
        let file = ConfigFileAsItWas::take();

        let mut ini = AppConfig::default().to_ini();
        ini.set(CONFIG_SECTION, "preview_mode", Some("both".to_string()));
        ini.set(
            CONFIG_SECTION,
            "toggle_key_target",
            Some("hover_only".to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "preview_enabled",
            Some(preview_enabled.to_string()),
        );
        ini.set(CONFIG_SECTION, "pin_enabled", Some("false".to_string()));
        fs::write(&file.path, ordered_text(&ini)).expect("the stranded file");

        let loaded = AppConfig::load();

        assert!(loaded.pin_enabled, "the pin gate is restored");
        assert_eq!(loaded.preview_enabled, preview_enabled);
        assert_eq!(loaded.toggle_key_target, ToggleKeyTarget::HoverOnly);
        assert!(
            fs::read_to_string(&file.path)
                .expect("the file where it was")
                .contains("pin_enabled=true"),
            "and the start writes the corrected pin gate back"
        );
    }
}

/// And the watcher's read repairs the same gate in what the app uses, leaving the file on disk
/// exactly as it stood: a reload never writes.
#[test]
fn a_watch_restores_a_stranded_pin_gate_without_writing_the_file() {
    let file = ConfigFileAsItWas::take();

    let mut ini = AppConfig::default().to_ini();
    ini.set(CONFIG_SECTION, "preview_mode", Some("both".to_string()));
    ini.set(
        CONFIG_SECTION,
        "toggle_key_target",
        Some("hover_only".to_string()),
    );
    ini.set(CONFIG_SECTION, "preview_enabled", Some("false".to_string()));
    ini.set(CONFIG_SECTION, "pin_enabled", Some("false".to_string()));
    let text = ordered_text(&ini);
    fs::write(&file.path, &text).expect("the stranded file");

    let mut watched = AppConfig::default();
    watched.reload_from_disk();

    assert!(watched.pin_enabled, "the pin gate is restored in memory");
    assert!(
        !watched.preview_enabled,
        "the hover gate is left as the file said"
    );
    assert_eq!(
        fs::read_to_string(&file.path).expect("the file where it was"),
        text,
        "the watcher's read wrote nothing of its own over the file"
    );
}

/// A legitimate pin gate off is left alone by both reads: the both target and the pin-only
/// target each have their own switch, and neither is stranded.
#[test]
fn a_start_and_a_watch_leave_a_legitimate_pin_gate_off_alone() {
    for target in ["both", "pin_only"] {
        let file = ConfigFileAsItWas::take();

        let mut ini = AppConfig::default().to_ini();
        ini.set(CONFIG_SECTION, "preview_mode", Some("both".to_string()));
        ini.set(
            CONFIG_SECTION,
            "toggle_key_target",
            Some(target.to_string()),
        );
        ini.set(CONFIG_SECTION, "pin_enabled", Some("false".to_string()));
        let text = ordered_text(&ini);
        fs::write(&file.path, &text).expect("the file with a legitimate pin gate off");

        let loaded = AppConfig::load();
        assert!(
            !loaded.pin_enabled,
            "a start leaves the pin gate off under `{target}`"
        );
        assert_eq!(
            fs::read_to_string(&file.path).expect("the file where it was"),
            text,
            "and nothing was written for it"
        );

        let mut watched = AppConfig::default();
        watched.reload_from_disk();
        assert!(!watched.pin_enabled, "and so does a watch under `{target}`");
    }
}

/// And the file a save wrote is the one the next start reads back, which is the whole of what
/// a setting being set means: the guard above only ever says no to a file that holds nothing
/// of this app's own, so a whole one reads as itself, under whatever name it is held.
#[test]
fn what_a_save_wrote_the_next_start_reads_back() {
    let _file = ConfigFileAsItWas::take();

    let written = AppConfig {
        pin_mode_audio_end_of_file: PinEndOfFile::Continue,
        hover_delay_ms: 137,
        ..Default::default()
    };
    written.save();

    let read_back = AppConfig::load();

    assert_eq!(read_back.pin_mode_audio_end_of_file, PinEndOfFile::Continue);
    assert_eq!(read_back.hover_delay_ms, 137);
}

/// The app's own save is not an edit: the watcher sees the file change, and the level it finds
/// there is one a hand may have moved past since. A half the file holds at what this process
/// last wrote is kept as the app has it, and is not reported as changed.
#[test]
fn a_level_this_process_wrote_is_not_read_back_over_the_one_in_hand() {
    let _file = ConfigFileAsItWas::take();

    let mut config = AppConfig {
        video_volume: 44,
        audio_volume: 44,
        ..Default::default()
    };
    config.save();

    config.video_volume = 21;
    config.audio_volume = 21;

    assert_eq!(
        config.reload_from_disk_keeping_our_own_levels(),
        (false, false),
        "a level this process wrote is not an edit to report"
    );
    assert_eq!(
        (config.video_volume, config.audio_volume),
        (21, 21),
        "and the level in hand is kept rather than the file's older one"
    );
}

/// A level written by something else is still an edit: the file holds one this process never
/// wrote, so it is read and reported.
#[test]
fn a_level_written_by_something_else_is_still_read_back() {
    let file = ConfigFileAsItWas::take();

    let ours = AppConfig {
        video_volume: 44,
        audio_volume: 44,
        ..Default::default()
    };
    ours.save();

    // Written straight to the file rather than through a save, which is what an edit by hand
    // is: there is nobody's own write for the reload to recognise.
    let edited = AppConfig {
        video_volume: 88,
        audio_volume: 88,
        ..Default::default()
    };
    fs::write(&file.path, ordered_text(&edited.to_ini())).expect("the edit on disk");

    let mut config = ours;
    assert_eq!(
        config.reload_from_disk_keeping_our_own_levels(),
        (true, true),
        "an edit somebody else made is a change on both halves"
    );
    assert_eq!((config.video_volume, config.audio_volume), (88, 88));
}

/// The folder a test has the app read and write is one of the test's own, and never the
/// machine's. A run of the app watches the machine's file every second and takes what it finds
/// in it, so a test that wrote there would change what that run had: the rest of what a start
/// read back was put right by the next write, and the one setting the test had named stayed —
/// a hover delay a hand had left at nothing holding a number no menu offers. This is the seam
/// that keeps a test off it (`ConfigFolderOfItsOwn`), and the test that says it is still there.
#[test]
fn a_tests_own_configuration_file_is_never_the_machines() {
    let file = ConfigFileAsItWas::take();
    let path = AppConfig::config_path().expect("the configuration file's path");

    assert!(
        path.starts_with(std::env::temp_dir()),
        "a test's configuration file is in a folder of the test's own, not the machine's"
    );
    assert_eq!(
        path, file.path,
        "and it is the file this test reads and writes"
    );
}

/// And that folder is handed to the thread that *took* it and to no other. The app is asked for its
/// configuration from wherever the app is running, and in a test binary that is a test's own thread:
/// an unguarded test — a tray menu, a chrome button, a save of its own — asking from its own thread
/// must be answered with the tests' own folder rather than with the folder a guarded test is in the
/// middle of a save and a read-back through.
#[test]
fn a_tests_own_folder_is_handed_to_the_thread_that_took_it_and_to_no_other() {
    let file = ConfigFileAsItWas::take();
    let mine = file
        .path
        .parent()
        .expect("the folder the file is in")
        .to_path_buf();

    assert_eq!(
        AppConfig::config_path()
            .expect("the configuration file's path")
            .parent(),
        Some(mine.as_path()),
        "the thread holding the folder is the one answered with it"
    );

    let elsewhere = std::thread::spawn(|| {
        AppConfig::config_path()
            .expect("the configuration file's path")
            .parent()
            .map(std::path::Path::to_path_buf)
    })
    .join()
    .expect("the thread that asked");

    assert_ne!(
        elsewhere,
        Some(mine),
        "and a test beside this one, asking from its own thread, is answered with the tests' own folder"
    );
}

/// The two controls an engine used to have are one list now, and a file written by the build
/// that had the pair is read as the item the pair meant: `Persistent` off — or not named at
/// all — was the away timer, and on was whatever the TTL said, `Indefinitely` where the file
/// names no time this build can read. A file with no switch is one this build wrote, so it says
/// what its own TTL says.
#[test]
fn an_engine_persistent_switch_is_read_as_the_ttl_item_it_meant() {
    let cases = [
        (None, None, EngineIdle::Away),
        (None, Some("false"), EngineIdle::Away),
        (None, Some("true"), EngineIdle::Indefinite),
        (Some("600"), None, EngineIdle::Seconds(600)),
        (Some("600"), Some("false"), EngineIdle::Away),
        (Some("600"), Some("true"), EngineIdle::Seconds(600)),
        (Some("indefinitely"), None, EngineIdle::Indefinite),
        (Some("indefinitely"), Some("false"), EngineIdle::Away),
        (Some("indefinitely"), Some("true"), EngineIdle::Indefinite),
        (Some("0"), None, EngineIdle::Seconds(0)),
        (Some("0"), Some("false"), EngineIdle::Away),
        (Some("0"), Some("true"), EngineIdle::Seconds(0)),
    ];

    for (idle_key, persistent_key, read) in [
        (
            "office_engine_idle",
            "office_engine_persistent",
            (|config: &AppConfig| config.office_engine_idle) as fn(&AppConfig) -> EngineIdle,
        ),
        (
            "webview_idle",
            "webview_persistent",
            |config: &AppConfig| config.webview_idle,
        ),
    ] {
        for (idle, persistent, expected) in cases {
            let mut ini = Ini::new();
            if let Some(value) = idle {
                ini.set(CONFIG_SECTION, idle_key, Some(value.to_string()));
            }
            if let Some(value) = persistent {
                ini.set(CONFIG_SECTION, persistent_key, Some(value.to_string()));
            }

            assert_eq!(
                read(&read_file(&mut ini)),
                expected,
                "`{idle_key}={idle:?}` with `{persistent_key}={persistent:?}`"
            );
        }
    }
}

/// And the switch is not written again: a file that still carries one is a file to write, and
/// what is written holds the item it was read as and no `*_persistent` line at all.
#[test]
fn a_file_written_after_the_switch_was_dropped_carries_no_persistent_line() {
    let persistent_keys = [
        "office_engine_persistent",
        "libreoffice_persistent",
        "webview_persistent",
    ];

    let mut ini = written_file();
    for key in persistent_keys {
        ini.set(CONFIG_SECTION, key, Some("true".to_string()));
    }
    ini.set(CONFIG_SECTION, "office_engine_idle", Some("0".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.office_engine_idle,
        EngineIdle::Seconds(0),
        "a persistent engine with no time of its own is one let go at once"
    );
    assert!(
        config.differs(&ini),
        "the file names a switch this build does not write, so it is one to write"
    );

    let written = ordered_text(&config.to_ini());
    for key in persistent_keys {
        assert!(!written.contains(key), "`{key}` is not written again");
    }
    assert!(written.contains("office_engine_idle=0"));
}

/// The two Office TTLs are one now, so a file written while there were two is read into
/// the one setting: `libreoffice_idle` on its own is the time the shared setting starts
/// at, and beside `office_engine_idle` it is not read — the key this build writes is
/// Microsoft Office's, and the other is not written again.
#[test]
fn a_libreoffice_idle_from_before_the_one_office_ttl_reads_into_it() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "libreoffice_idle", Some("1800".to_string()));

    assert_eq!(
        read_file(&mut ini).office_engine_idle,
        EngineIdle::Seconds(1800),
        "a file naming only the LibreOffice engine's old idle time keeps that time, under \
         the one Office setting"
    );

    ini.set(
        CONFIG_SECTION,
        "office_engine_idle",
        Some("300".to_string()),
    );
    let config = read_file(&mut ini);

    assert_eq!(
        config.office_engine_idle,
        EngineIdle::Seconds(300),
        "and where both are named, `office_engine_idle` is the one read"
    );

    let written = ordered_text(&config.to_ini());
    assert!(
        !written.contains("libreoffice_idle="),
        "the old key is not written again"
    );
    assert!(written.contains("office_engine_idle=300"));
}

/// The mpv TTL is a setting of its own: read from its own key, written as what it holds, and
/// `Away` until someone picks one — which is the same list the other three engines are offered,
/// so a choice made in the menu is the choice the next read finds.
#[test]
fn the_mpv_ttl_is_read_from_its_own_key() {
    assert_eq!(AppConfig::default().video_engine_idle, EngineIdle::Away);

    for idle in [
        EngineIdle::Away,
        EngineIdle::Seconds(30),
        EngineIdle::Seconds(60),
        EngineIdle::Seconds(300),
        EngineIdle::Seconds(600),
        EngineIdle::Seconds(1800),
        EngineIdle::Seconds(3600),
        EngineIdle::Indefinite,
        EngineIdle::Seconds(0),
    ] {
        let mut ini = written_file();
        ini.set(CONFIG_SECTION, "video_engine_idle", Some(idle.as_str()));

        let config = read_file(&mut ini);

        assert_eq!(config.video_engine_idle, idle, "{idle:?} read back");
        assert_eq!(
            config.to_ini().get_map_ref()[CONFIG_SECTION]
                .get("video_engine_idle")
                .cloned()
                .flatten(),
            Some(idle.as_str()),
            "and written as the item it is"
        );
        assert!(
            !config.differs(&ini),
            "a file holding this item is a file there is nothing to write"
        );
        assert!(
            !config.to_ini().get_map_ref()[CONFIG_SECTION]
                .keys()
                .any(|key| key.ends_with("_persistent")),
            "nothing is written beside it"
        );
    }
}

/// The values that move a key whose own value a generic one cannot: a word from a fixed
/// vocabulary — an enum's own spelling, a scale's — is turned away by the read when it is not one
/// the setting keeps, so a word with something added to it changes nothing and the key reads as
/// one nothing loads. Each of these names a value the read does accept, and the check below holds
/// the setting to it the same way a switch or a number is held: an alternative that the setting
/// keeps has to reach the setting.
const ANOTHER_VALUE: &[(&str, &str)] = &[
    ("audio_seek", "start"),
    ("avoid_mode", "off"),
    ("dds_background", "black"),
    ("design_background", "black"),
    ("design_scale", "50"),
    ("document_scale", "50"),
    ("ebook_scale", "50"),
    ("f3d_idle", "30"),
    ("font_background", "black"),
    ("hdr_tone_map", "aces"),
    ("html_background", "black"),
    ("hover_chrome_bar", "chrome_bar"),
    ("hover_chrome_transparency", "70"),
    ("hover_info_mode", "verbose"),
    ("hover_info_panel_horizontal", "two_columns"),
    ("hover_info_panel_position", "left"),
    ("hover_info_panel_vertical", "three_columns"),
    ("image_background", "black"),
    ("markdown_mode", "source"),
    ("model_scale", "50"),
    ("office_engine", "libreoffice"),
    ("office_engine_idle", "30"),
    ("office_fallback", "microsoft_office"),
    ("pin_info_mode", "verbose"),
    ("pin_minimize_to", "taskbar"),
    ("pin_out_of_focus", "close"),
    ("pin_scaling_mode", "use_scaling_settings"),
    ("pin_shortcuts_mode", "global"),
    ("pin_mode_audio_end_of_file", "pause"),
    ("pin_mode_audio_seek", "middle"),
    ("pin_mode_video_end_of_file", "pause"),
    ("pin_nav_audio", "all"),
    ("pin_nav_image", "all"),
    ("pin_nav_others", "category"),
    ("pin_nav_video", "all"),
    ("preview_mode", "pin_only"),
    ("toggle_key_target", "both"),
    ("text_scale", "50"),
    ("theme", "dark"),
    ("trigger_key_mode", "enable"),
    ("vector_background", "black"),
    ("vector_scale", "50"),
    ("video_engine", "mpv"),
    ("video_engine_idle", "30"),
    ("webp_playback_fps", "30"),
    ("animated_fps_max", "120"),
    ("webview_idle", "30"),
    ("webview_pdf_idle", "30"),
    ("zoom_background", "white"),
];

/// The values tried on the keys not named above: a switch turned over, a number moved by one, and
/// a word with something added to it. Any one of them is enough for the key to have been read —
/// what is held here is that the setting moved, not where it moved to.
fn other_values(value: &str) -> Vec<String> {
    let mut others = Vec::new();

    match value {
        "true" => others.push("false".to_string()),
        "false" => others.push("true".to_string()),
        _ => {}
    }
    if let Ok(number) = value.parse::<i64>() {
        others.push((number + 1).to_string());
    }
    if let Ok(number) = value.parse::<f64>() {
        others.push((number + 1.0).to_string());
    }
    others.push(format!("{value}rhn"));
    others.push(format!("rhn{value}"));
    others.dedup();

    others
}

/// Every key the file writes is a key the file reads: each one is given a value that is not the
/// one this build writes, the text of the file is read back, and the configuration that comes out
/// has to be one the default configuration is not.
///
/// This is the half the round trip above cannot see. That test holds a file written from a
/// configuration against the configuration read back out of it, so a key that nothing reads
/// passes it whenever the value it was written with was the value a fresh configuration starts at
/// — which is every key the test does not set, and every key a later change adds. Such a key is a
/// setting a user cannot set: the menu moves it, `to_ini` writes it, and the next load puts it
/// back where it started with nothing red anywhere.
#[test]
fn every_key_the_file_writes_is_a_key_the_file_reads() {
    let defaults = AppConfig::default().to_ini();
    let default_text = ordered_text(&defaults);
    let mut checked = 0;

    // A name written down here that the file no longer holds is a line that moves nothing, and
    // the key it used to stand for would be left to a generic value that changes nothing either.
    let written: Vec<&str> = defaults
        .get_map_ref()
        .values()
        .flat_map(|keys| keys.keys().map(String::as_str))
        .collect();
    for (key, _) in ANOTHER_VALUE {
        assert!(
            written.contains(key),
            "`{key}` is named as a key a value of its own vocabulary moves, and the file writes \
             no such key: take it out of `ANOTHER_VALUE`"
        );
    }

    for (section, keys) in defaults.get_map_ref() {
        for (key, value) in keys {
            let Some(value) = value else {
                panic!("`{key}` is written with no value at all")
            };

            // A number the file carries about itself is not a setting: nothing reads it into a
            // field, and what reads it is `migrate` on the way past (see `KEYS_NOTHING_READS`).
            if KEYS_NOTHING_READS.contains(&key.as_str()) {
                continue;
            }

            // The keys one of these moves are the ones a word of their own vocabulary answers.
            let others = match ANOTHER_VALUE
                .iter()
                .find(|(named, _)| *named == key.as_str())
            {
                Some((_, other)) => vec![other.to_string()],
                None => other_values(value),
            };

            let mut moved = false;
            for other in &others {
                let mut ini = Ini::new();
                ini.read(default_text.clone())
                    .expect("a file this app wrote");
                ini.set(section, key, Some(other.clone()));

                let mut config = AppConfig::default();
                config.apply_ini(&ini);
                if ordered_text(&config.to_ini()) != default_text {
                    moved = true;
                    break;
                }
            }

            checked += 1;
            assert!(
                moved,
                "`{key}` is written to the file and not read back from it: none of {others:?} \
                 moved the setting, so a value set in the menu is the value a fresh configuration \
                 starts at on the next load. Read it in `apply_ini`, or — for a key nothing is \
                 meant to read — say so where the file writes it"
            );
        }
    }

    assert!(
        checked > 100,
        "the file holds more than a hundred keys and this found {checked}, so the file is not \
         being walked"
    );
}
