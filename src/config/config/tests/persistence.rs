use super::*;

/// Legacy merge into `document_cache_mb`: when `document_cache_mb` is absent or unparseable,
/// `src/config/config/ini_mapping.rs::AppConfig::apply_ini` seeds it from `office_cache_mb`
/// and/or `libre_cache_mb`, each clamped by `sanitize_document_cache_mb`, taking the larger.
/// `to_ini` never writes either legacy key, so a file holding one differs and the rewrite drops
/// it.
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

/// `AppConfig::differs` is true when any key of `AppConfig::to_ini()` is missing from the file or
/// holds a different value: a hand-deleted line or section, or a key added to the build since the
/// file was written. `written_file()` (exactly `to_ini()`'s keys and values, no extras) is not a
/// reason to write.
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

/// `differs` compares both ways: any key in the file that `to_ini()` does not write (a user key
/// or a user section) yields `true`, and the next `save` regenerates the text without it.
/// Comments, blank lines and key order are not in the parsed `Ini` and are not compared;
/// headings are checked separately against the raw text (`headings_are_old`).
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

/// Unreadable or out-of-range values are normalized on read and the file then `differs`: an
/// unknown `hdr_tone_map` name keeps `DEFAULT_HDR_TONE_MAP` (`Curve::Reinhard`),
/// `spinner_delay_ms` clamps to `MAX_SPINNER_DELAY_MS`, and `tick_ms` clamps to
/// `MIN_TICK_MS..=MAX_TICK_MS` (`src/config/config/defaults.rs::sanitize_tick_ms`), so the next
/// `save` writes back the value the app is actually using.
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

    // Same for clamped values: spinner_delay_ms above MAX_SPINNER_DELAY_MS reads as the ceiling.
    let mut ini = written_file();
    ini.set(
        CONFIG_SECTION,
        "spinner_delay_ms",
        Some((MAX_SPINNER_DELAY_MS * 10).to_string()),
    );

    let config = read_file(&mut ini);

    assert_eq!(config.spinner_delay_ms, MAX_SPINNER_DELAY_MS);
    assert!(config.differs(&ini));

    // `tick_ms` clamps at both ends (`sanitize_tick_ms`: `MIN_TICK_MS..=MAX_TICK_MS`); `0` reads
    // as `MIN_TICK_MS`.
    let mut ini = written_file();
    ini.set(CONFIG_SECTION, "tick_ms", Some("0".to_string()));

    let config = read_file(&mut ini);

    assert_eq!(
        config.tick_ms, MIN_TICK_MS,
        "a tick of nothing is the floor"
    );
    assert!(config.differs(&ini));
}

/// Round-trip invariant for `AppConfig::to_ini`/`apply_ini`/`ordered_text`: for the default
/// config and a config touching enums, scales, floats, budgets, paths and idle times,
/// `ordered_text(&to_ini())` -> `Ini::read` -> `apply_ini` -> `ordered_text(&to_ini())` is
/// byte-identical and `differs` is false.
/// WHY: `AppConfig::load` rewrites the file when `differs` is true, so a value that did not
/// round-trip would be rewritten on every start.
/// XREF: `src/config/config/ini_mapping.rs::AppConfig::to_ini`, `apply_ini`, `differs`;
/// `src/config/config/settings_io.rs::ordered_text`.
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

/// `src/formats/lists/list_store.rs::repair_older_lists` must be idempotent: it runs on every
/// `AppConfig::load` and `reload_from_disk` and returns `true` only when it rewrote a list. A
/// second pass on the repaired text returns `false` and leaves the text identical, so `load`
/// does not see `repaired` and rewrite the file (mtime churn the watcher would read as an edit).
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

/// `repair_older_lists` identifies app-written lists by exact entry set (`same_entries`,
/// order-insensitive): a list whose entries equal any `before` snapshot is replaced with the
/// current built-in. `IMAGE_EXTENSIONS_BEFORE_DDS` is the built-in list from before `dds` was
/// added, so the read gains `dds`; any other edit keeps the user's list
/// (`src/config/config/tests/extension_lists.rs::an_image_list_anyone_has_edited_is_kept_as_written`).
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

/// `src/config/config/settings_io.rs::take_reset_markers` returns `(settings, extensions)` for
/// `reset-settings.marker` / `reset-extensions.marker` and deletes each file it finds: `load`
/// applies `reset_to_recommended` / `reset_extension_lists` once and saves, so a marker left
/// behind would re-apply on later starts after the user changed settings.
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

/// `mpv_path` is one of eight engine `*_path` keys (`mpv`, `ffmpeg`, `f3d`, `libreoffice`,
/// `onlyoffice`, `wordcraft`, `gridcraft`, `deckcraft`): `to_ini` writes it as held, `apply_ini`
/// trims it with `sanitize_program_path`, and empty means no pick, so the resolver falls back to
/// the first detected install (`src/formats/codecs.rs::resolve_mpv`,
/// `src/config/config/defaults.rs::DEFAULT_MPV_PATH`).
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

/// `ffmpeg_path` stores the picked install as its folder's `ffplay.exe` when all three programs
/// exist (`src/formats/codecs.rs::ffmpeg_installation_of`); `to_ini` writes it as held,
/// `apply_ini` trims it with `sanitize_program_path`, and empty means no pick, so the resolver
/// falls back to the first detected install (`src/formats/codecs.rs::resolve_ffmpeg`,
/// `src/config/config/defaults.rs::DEFAULT_FFMPEG_PATH`).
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

/// Test guard for the app's `config.ini`: holds a per-test folder from
/// `src/config/config/settings_io.rs::ConfigFolderOfItsOwn` and the `config.ini` path inside it.
///
/// CONTRACT: `ConfigFolderOfItsOwn::take` serializes guarded tests with `FILE_TURN`, points
/// `AppConfig::config_path` at the per-test folder for the taking thread only, and removes the
/// folder on drop. Test builds never resolve the machine's folder
/// (`src/config/config/settings_io.rs::AppConfig::folder` under `cfg(test)`), so a test cannot
/// disturb a running app that watches its own `config.ini`.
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

/// `read_ini` returns `None` when `Ini::read` fails or `[settings]` is missing/empty: empty
/// text, `[settings]` alone, list-only files and text with no `[settings]` section are not
/// configurations. CONTRACT: any key under `[settings]` makes the file readable.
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

/// Zero-length `config.ini` (a cut-short write): `read_ini` returns `None`, so `AppConfig::load`
/// leaves the file untouched (not a first run: the path exists) and `reload_from_disk` changes
/// nothing and writes nothing; both keep defaults in memory
/// (`pin_mode_audio_end_of_file == DEFAULT_PIN_MODE_AUDIO_END_OF_FILE`).
/// WHY: writing defaults over an unreadable file would replace whatever was there.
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

/// `AppConfig::save` stages `ordered_text(&to_ini())` at `Path::with_extension("ini.new")`,
/// fsyncs it, then renames it over `config.ini`; on success no staged file remains and the
/// content equals `ordered_text(&config.to_ini())`.
/// GOTCHA: when the rename fails `save` removes the staged file and writes `config.ini` in place
/// (`src/config/config/settings_io.rs::AppConfig::save`).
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

/// Stranded pin gate (`src/config/config/app_config.rs::AppConfig::pin_gate_is_stranded`:
/// `preview_mode == Both`, `toggle_key_target == HoverOnly`, `pin_enabled == false`):
/// `AppConfig::load` repairs it in memory (`repair_stranded_pin_gate` sets `pin_enabled = true`
/// only), then `differs` is true and `load` writes `pin_enabled=true` back; `preview_enabled` is
/// left as the file says for both values.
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

/// `AppConfig::reload_from_disk` calls `repair_stranded_pin_gate` on its in-memory copy and never
/// writes: there is no `save` path in reload, so the file on disk stays byte-identical.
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

/// `pin_enabled = false` under `toggle_key_target` `both` or `pin_only` is not stranded:
/// `pin_gate_is_stranded` requires `preview_mode == Both` plus `toggle_key_target == HoverOnly`
/// (`src/config/config/app_config.rs::AppConfig::pin_gate_is_stranded`), so `load` and
/// `reload_from_disk` leave `pin_enabled` false and `load` writes nothing.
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

/// `save` -> `load` round trip for non-default values (`pin_mode_audio_end_of_file`,
/// `hover_delay_ms`): the saved file has a non-empty `[settings]`, so `read_ini` accepts it and
/// `AppConfig::load` returns the same values.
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

/// `AppConfig::reload_from_disk_keeping_our_own_levels` compares the reloaded
/// `(video_volume, audio_volume)` against `LAST_WRITTEN_LEVELS` (set by the last successful
/// `save`, `src/config/config/settings_io.rs`): a half the file holds at the last written value
/// keeps the in-memory value and is not reported changed. Here both levels moved in memory after
/// `save`, so the reload returns `(false, false)` and `(21, 21)` stays.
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

/// A level in the file that differs from `LAST_WRITTEN_LEVELS` (written directly with `fs::write`,
/// bypassing `save`) is taken from the reload and reported changed: both halves return `true` and
/// `(88, 88)` replaces `(44, 44)`.
#[test]
fn a_level_written_by_something_else_is_still_read_back() {
    let file = ConfigFileAsItWas::take();

    let ours = AppConfig {
        video_volume: 44,
        audio_volume: 44,
        ..Default::default()
    };
    ours.save();

    // Bypass save so LAST_WRITTEN_LEVELS stays at (44, 44); the reload sees (88, 88) as an
    // outside edit.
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

/// Test builds resolve `AppConfig::config_path` under `std::env::temp_dir()`
/// (`src/config/config/settings_io.rs::test_folder`), never the machine's roaming profile; here
/// it equals the `ConfigFileAsItWas` path. A live app watches the machine's `config.ini`
/// (`src/main.rs::watch_the_configuration`), so a test writing there would alter its state.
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

/// `src/config/config/settings_io.rs::HELD_FOLDER` records `(ThreadId, path)` and `test_folder`
/// returns that path only to the thread that took the guard; every other thread gets the
/// per-process `rust-hover-preview-tests-<pid>` folder. Keeps unguarded tests (tray, chrome,
/// saves) off a guarded test's folder mid save/read-back.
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

/// Legacy `*_persistent` truth table
/// (`src/config/config/ini_mapping.rs::engine_idle_from_ini`), exercised for
/// `office_engine_idle`/`office_engine_persistent` and `webview_idle`/`webview_persistent`:
/// `persistent=false` -> `EngineIdle::Away` (ignores `*_idle`); `persistent=true` -> parsed
/// `*_idle`, or `EngineIdle::Indefinite` when absent/unparseable; switch absent/unparseable ->
/// parsed `*_idle`, or `EngineIdle::Away`.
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

/// `to_ini` never writes `office_engine_persistent`, `libreoffice_persistent` or
/// `webview_persistent`: a file carrying any of them has extra keys for `differs` (true), and the
/// rewrite keeps only the read item (`office_engine_idle=0` here, from
/// `office_engine_persistent=true` plus `office_engine_idle=0`).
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

/// Legacy `libreoffice_idle` seeds the shared `office_engine_idle` only when neither
/// `office_engine_idle` nor a parseable `office_engine_persistent` is present
/// (`src/config/config/ini_mapping.rs::AppConfig::apply_ini`, where it pairs with legacy
/// `libreoffice_persistent` through `engine_idle_from_ini`); otherwise `office_engine_idle` wins.
/// `libreoffice_idle` is absent from `to_ini`, so a rewrite drops it.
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

/// `video_engine_idle` reads/writes its own key through `EngineIdle::from_str`/`as_str` and
/// defaults to `EngineIdle::Away`. Every choice in `src/shell/tray/ids.rs::ENGINE_IDLE_CHOICES`
/// round-trips through `apply_ini`/`to_ini` with `differs` false and no `*_persistent` key; the
/// same choices are offered by the other idle rows (`office_engine_idle`, `webview_idle`,
/// `webview_pdf_idle`, `f3d_idle` via `src/shell/tray/submenus.rs::append_engine_idle_menu`).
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

/// Explicit `(key, value)` alternatives used instead of `other_values`' generic mutants for the
/// named keys; needed where the default is a fixed-vocabulary word (enum spelling, scale,
/// background) or sits at a clamp ceiling so generic mutations are rejected or clamped back.
/// Each entry must name a key `AppConfig::to_ini` writes and a value `apply_ini` accepts that
/// changes `to_ini()` output; `every_key_the_file_writes_is_a_key_the_file_reads` uses the named
/// value instead of `other_values` for that key. The list need not be minimal.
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

/// Generic mutations tried on every written key not listed in `ANOTHER_VALUE`: flip `true`/
/// `false`, `+1` for integers and floats, and `"rhn"` prepended and appended (deduplicated).
/// Any one mutant that changes `to_ini()` output proves the key is read.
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

/// Every key `AppConfig::to_ini` writes (all sections) must be read by `apply_ini`: each key is
/// mutated to a non-default value in the default file text, and the resulting `to_ini()` text must
/// differ from the default text.
/// WHY: `a_file_the_app_wrote_is_one_it_reads_back_as_itself` cannot catch a write-only key
/// whose written value equals the fresh default; such a key is settable in the menu and silently
/// reset on the next load with no error. `KEYS_NOTHING_READS` and `ANOTHER_VALUE` handle the
/// exceptions, and the loop asserts more than 100 keys were visited so a broken `to_ini` cannot
/// pass vacuously.
#[test]
fn every_key_the_file_writes_is_a_key_the_file_reads() {
    let defaults = AppConfig::default().to_ini();
    let default_text = ordered_text(&defaults);
    let mut checked = 0;

    // Guard against stale `ANOTHER_VALUE` entries: every named key must still exist in `to_ini`
    // output, else the test fails asking for that dead entry to be removed.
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

            // Skip `KEYS_NOTHING_READS` (`src/config/config/ini_mapping.rs`): the `config_version`
            // and `min_reader` stamps are consumed by `migrate`, `custom_preset_order` by
            // `custom_presets::read_all`; no `AppConfig` field holds them.
            if KEYS_NOTHING_READS.contains(&key.as_str()) {
                continue;
            }

            // A key listed in `ANOTHER_VALUE` gets only its vocabulary value; all others get
            // `other_values`' generic mutations.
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
