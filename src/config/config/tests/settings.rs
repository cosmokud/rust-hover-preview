use super::*;

/// The preview shortcut is a key setting like the pin's: it starts at F7, a file that names
/// another one is read as that key, and a blank line is nothing to bind rather than a key
/// with no name.
#[test]
fn the_preview_shortcut_key_is_read_from_its_own_key() {
    assert_eq!(AppConfig::default().toggle_key, DEFAULT_TOGGLE_KEY);
    assert_eq!(DEFAULT_TOGGLE_KEY, "f7");

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "toggle_key",
        Some("ctrl+alt+f8".to_string()),
    );
    assert_eq!(read_file(&mut ini).toggle_key, "ctrl+alt+f8");

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "toggle_key", Some("   ".to_string()));
    assert_eq!(
        read_file(&mut ini).toggle_key,
        DEFAULT_TOGGLE_KEY,
        "a blank setting is nothing to bind, so the default stands"
    );
}

/// The delay a hover's load is given before the spinner goes up is a setting of its
/// own, read from its own key in milliseconds: `0` is a delay like any other, and a
/// number past the ceiling is reduced to it.
#[test]
fn the_spinner_delay_is_read_from_its_own_key() {
    assert_eq!(
        AppConfig::default().spinner_delay_ms,
        DEFAULT_SPINNER_DELAY_MS,
        "a load is given a quarter of a second unless the file says otherwise"
    );

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "spinner_delay_ms", Some("900".to_string()));

    let config = read_file(&mut ini);
    assert_eq!(config.spinner_delay_ms, 900);

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "spinner_delay_ms", Some("0".to_string()));

    let config = read_file(&mut ini);
    assert_eq!(config.spinner_delay_ms, 0, "`0` is a delay like any other");

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "spinner_delay_ms",
        Some((MAX_SPINNER_DELAY_MS + 1).to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(config.spinner_delay_ms, MAX_SPINNER_DELAY_MS);
}

/// The give-up bound every converter engine is ended by is one setting, read from its own
/// key in seconds: sixty by default, a number past either end brought to that end.
#[test]
fn the_engine_give_up_bound_is_read_from_its_own_key() {
    assert_eq!(
        AppConfig::default().engine_give_up_seconds,
        DEFAULT_ENGINE_GIVE_UP_SECS,
        "a conversion is given a minute unless the file says otherwise"
    );
    assert_eq!(DEFAULT_ENGINE_GIVE_UP_SECS, 60);

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "engine_give_up_seconds",
        Some("120".to_string()),
    );
    assert_eq!(read_file(&mut ini).engine_give_up_seconds, 120);

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "engine_give_up_seconds",
        Some("0".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).engine_give_up_seconds,
        MIN_ENGINE_GIVE_UP_SECS,
        "a bound of nothing is brought to the shortest one"
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "engine_give_up_seconds",
        Some((MAX_ENGINE_GIVE_UP_SECS + 1).to_string()),
    );
    assert_eq!(
        read_file(&mut ini).engine_give_up_seconds,
        MAX_ENGINE_GIVE_UP_SECS
    );
}

/// The duration a pinned image's bounce takes to settle is a setting of its own, read from
/// its own key in milliseconds: `0` is no bounce, and a number past the ceiling is reduced to it.
#[test]
fn the_pin_zoom_bounce_duration_is_read_from_its_own_key() {
    assert_eq!(
        AppConfig::default().pin_zoom_bounce_ms,
        DEFAULT_PIN_ZOOM_BOUNCE_MS,
        "a bounce takes 100 ms unless the file says otherwise"
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "pin_zoom_bounce_ms",
        Some("480".to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(config.pin_zoom_bounce_ms, 480);

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "pin_zoom_bounce_ms", Some("0".to_string()));

    let config = read_file(&mut ini);
    assert_eq!(
        config.pin_zoom_bounce_ms, 0,
        "`0` is a duration like any other"
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "pin_zoom_bounce_ms",
        Some((MAX_PIN_ZOOM_BOUNCE_MS + 1).to_string()),
    );

    let config = read_file(&mut ini);
    assert_eq!(config.pin_zoom_bounce_ms, MAX_PIN_ZOOM_BOUNCE_MS);

    // Also accepts fallback names if present
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "zoom_bounce_ms", Some("350".to_string()));
    assert_eq!(read_file(&mut ini).pin_zoom_bounce_ms, 350);

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "pin_bounce_ms", Some("300".to_string()));
    assert_eq!(read_file(&mut ini).pin_zoom_bounce_ms, 300);
}

/// The bounce gate, snap-back speed, and drift power are settings of their own with fallbacks and sanitization.
#[test]
fn the_pin_zoom_bounce_gate_speed_and_power_are_read_from_their_own_keys() {
    assert_eq!(
        AppConfig::default().pin_zoom_bounce_gate,
        DEFAULT_PIN_ZOOM_BOUNCE_GATE
    );
    assert_eq!(
        AppConfig::default().pin_zoom_bounce_speed_ms,
        DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS
    );
    assert_eq!(
        AppConfig::default().pin_zoom_bounce_power,
        DEFAULT_PIN_ZOOM_BOUNCE_POWER
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "pin_zoom_bounce_gate",
        Some("false".to_string()),
    );
    ini.set(
        CONFIG_SECTION,
        "pin_zoom_bounce_speed_ms",
        Some("35".to_string()),
    );
    ini.set(
        CONFIG_SECTION,
        "pin_zoom_bounce_power",
        Some("0.08".to_string()),
    );

    let config = read_file(&mut ini);
    assert!(
        !config.pin_zoom_bounce_gate,
        "the key's own false, not the default's true"
    );
    assert_eq!(config.pin_zoom_bounce_speed_ms, 35);
    assert!((config.pin_zoom_bounce_power - 0.08).abs() < 1e-4);

    // Percentage input for power: e.g. "5" -> 0.05
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "pin_zoom_bounce_power",
        Some("5".to_string()),
    );
    assert!((read_file(&mut ini).pin_zoom_bounce_power - 0.05).abs() < 1e-4);

    // Fallbacks
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "pin_zoom_bounce_enabled",
        Some("false".to_string()),
    );
    ini.set(CONFIG_SECTION, "bounce_speed_ms", Some("40".to_string()));
    ini.set(CONFIG_SECTION, "bounce_power", Some("0.02".to_string()));

    let config = read_file(&mut ini);
    assert!(
        !config.pin_zoom_bounce_gate,
        "the retired key's false turns the gate off too"
    );
    assert_eq!(config.pin_zoom_bounce_speed_ms, 40);
    assert!((config.pin_zoom_bounce_power - 0.02).abs() < 1e-4);
}

/// The audio mark's vertical offset is read from its own key, with fallbacks and clamping.
#[test]
fn the_audio_mark_offset_y_is_read_from_its_own_key() {
    assert_eq!(
        AppConfig::default().audio_mark_offset_y,
        DEFAULT_AUDIO_MARK_OFFSET_Y,
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "audio_mark_offset_y",
        Some("-1.5".to_string()),
    );
    assert_eq!(read_file(&mut ini).audio_mark_offset_y, -1.5);

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "audio_mark_vertical_offset",
        Some("2.0".to_string()),
    );
    assert_eq!(read_file(&mut ini).audio_mark_offset_y, 2.0);

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "audio_mark_y_offset",
        Some("-3".to_string()),
    );
    assert_eq!(read_file(&mut ini).audio_mark_offset_y, -3.0);

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "audio_mark_vertical_alignment",
        Some("1".to_string()),
    );
    assert_eq!(read_file(&mut ini).audio_mark_offset_y, 1.0);

    // Clamping past limits
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "audio_mark_offset_y",
        Some("150".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).audio_mark_offset_y,
        MAX_AUDIO_MARK_OFFSET_Y
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "audio_mark_offset_y",
        Some("-200".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).audio_mark_offset_y,
        MIN_AUDIO_MARK_OFFSET_Y
    );
}

/// The settings section is written under the headings the tray lists its menus under, in
/// the order the tray lists them, with the keys of a heading in alphabetical order and the
/// file lists left to the sections below — which is the shape a person reads, rather than
/// one alphabetical run of every key the app knows.
#[test]
fn the_settings_are_written_under_the_headings_the_tray_lists_them_under() {
    let mut ini = Ini::new();
    // Set out of order, and out of the order the headings run in, so what is tested is the
    // writer's order rather than the order they were handed over in.
    ini.set(CONFIG_SECTION, "video_volume", Some("50".to_string()));
    ini.set(CONFIG_SECTION, "avoid_mode", Some("details".to_string()));
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    ini.set(
        CONFIG_SECTION,
        "image_background",
        Some("white".to_string()),
    );
    ini.set(
        lists::IMAGE.section,
        "extensions",
        Some("png,jpg".to_string()),
    );

    assert_eq!(
        ordered_text(&ini),
        "\
[settings]
; General
preview_enabled=true

; Placement
avoid_mode=details

; Background
image_background=white

; Volume
video_volume=50

[image]
extensions=png,jpg
"
    );
}

/// The engine settings are written under a heading of their own, below the one the caches
/// and the budget are under, which is where the tray lists them.
#[test]
fn the_engine_settings_are_written_under_a_heading_of_their_own() {
    let written = ordered_text(&AppConfig::default().to_ini());

    let performance = written
        .find("; Performance\n")
        .expect("the settings are grouped under a heading for what the app costs");
    let engine = written
        .find("; Engine\n")
        .expect("and under one for the engines themselves");
    let advanced = written
        .find("; Advanced\n")
        .expect("and under one for the settings the tray has no item for");

    assert!(
        performance < engine,
        "the caches are listed above the engines"
    );
    assert!(engine < advanced, "and the engines above the rest");

    let under_engine = &written[engine..advanced];
    for key in [
        "office_engine",
        "office_engine_idle",
        "webview_idle",
        "webview_pdf_idle",
    ] {
        assert!(under_engine.contains(key), "`{key}` is under `Engine`");
    }
    for key in [
        "animated_webp_budget_mb",
        "decode_budget_gb",
        "image_cache_mb",
    ] {
        assert!(!under_engine.contains(key), "`{key}` is not under `Engine`");
    }

    // A file this build wrote is a file there is nothing to write again, which is what keeps
    // the watcher from writing the file it has just read back.
    assert!(
        !headings_are_old(&written),
        "a file this build wrote needs nothing done to it"
    );
}

/// A file grouped the way an older build grouped it is written again under the headings of
/// this one. A heading is a comment, so what such a file holds is read exactly as any other
/// file is: the grouping is the one thing about it that is not what this build writes, and
/// the one thing that a write puts right.
#[test]
fn a_file_written_before_the_settings_were_regrouped_is_written_again() {
    let written = ordered_text(&AppConfig::default().to_ini());

    // The same file as an older build wrote it: the engines had no heading of their own, so
    // the settings they are named by sat among the caches and the budget.
    let older = written.replace("; Engine\n", "");
    assert!(
        headings_are_old(&older),
        "a file with no heading for the engines is one to write again"
    );

    // A file with every heading, listed in the order the build before this one listed them —
    // the engines above the caches — is one to write again as well: the menus were
    // rearranged, and the headings say so.
    let (head, rest) = written
        .split_once("; Performance\n")
        .expect("a heading for the caches");
    let (performance, rest) = rest
        .split_once("; Engine\n")
        .expect("a heading for the engines");
    let (engine, tail) = rest
        .split_once("; Advanced\n")
        .expect("a heading for the rest");
    let rearranged =
        format!("{head}; Engine\n{engine}; Performance\n{performance}; Advanced\n{tail}");
    assert!(
        headings_are_old(&rearranged),
        "a file listing the headings in another order is one to write again"
    );

    // An editor that saves the file with the other line ending leaves one there is nothing
    // to write either: the heading is still the line it was, and what an editor adds to the
    // end of it is not the app's business.
    assert!(
        !headings_are_old(&written.replace('\n', "\r\n")),
        "a heading is not read by the line ending it happens to have"
    );

    // And the keys are read the same either way, which is why the grouping can be put right
    // without anything being migrated: what moved is the comment, not the setting.
    let mut read_back = Ini::new();
    assert!(read_back.read(older).is_ok());
    assert_eq!(
        read_back.get(CONFIG_SECTION, "office_engine"),
        Some("microsoft_office".to_string())
    );
}

/// Every setting the app writes is a setting the heading table names. The table is what the
/// headings of a file are written from, and it is what the repair reads to tell whether a
/// file is missing a setting, so a key `save` writes that the table does not name would be
/// written under `; Ungrouped` — and its absence from a file would never be noticed.
#[test]
fn every_setting_the_app_writes_is_one_the_table_names() {
    let written = AppConfig::default().to_ini();
    let keys = written
        .get_map_ref()
        .get(CONFIG_SECTION)
        .expect("a settings section");

    for key in keys.keys() {
        assert!(
            SETTING_GROUPS
                .iter()
                .any(|(_, group)| group.contains(&key.as_str())),
            "`{key}` is written by `save` and named by no heading"
        );
    }

    assert_eq!(
        keys.len(),
        SETTING_GROUPS
            .iter()
            .map(|(_, group)| group.len())
            .sum::<usize>(),
        "the table names as many settings as `save` writes"
    );
}

/// A heading is a comment, so the file the app writes is one it can read back: the reader
/// steps over the headings and the blank lines they are kept apart by, and every value
/// comes back as it was written.
#[test]
fn a_file_written_under_the_headings_reads_back_as_it_was() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "avoid_mode", Some("details".to_string()));
    ini.set(CONFIG_SECTION, "hover_delay_ms", Some("200".to_string()));
    ini.set(
        lists::VECTOR.section,
        "extensions",
        Some("svg,svgz".to_string()),
    );

    let mut read_back = Ini::new();
    read_back
        .read(ordered_text(&ini))
        .expect("a file this app wrote is one it can read");

    assert_eq!(
        read_back.get(CONFIG_SECTION, "avoid_mode"),
        Some("details".to_string())
    );
    assert_eq!(
        read_back.get(CONFIG_SECTION, "hover_delay_ms"),
        Some("200".to_string())
    );
    assert_eq!(
        read_back.get(lists::VECTOR.section, "extensions"),
        Some("svg,svgz".to_string())
    );
}

/// A setting the table has not been told about is written last, under a heading of its
/// own: a key added to `save` and forgotten there lands at the bottom of the file where it
/// can be seen, rather than inside a heading it has nothing to do with or nowhere at all.
#[test]
fn a_setting_the_table_does_not_know_is_written_under_its_own_heading() {
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "something_new", Some("1".to_string()));
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));

    assert_eq!(
        ordered_text(&ini),
        "\
[settings]
; General
preview_enabled=true

; Ungrouped
something_new=1
"
    );
}

/// One setting belongs to one heading. A key listed under two of them is written under
/// both, and since what is read back is the key rather than the heading, the second one is
/// the one the setting takes.
#[test]
fn every_setting_belongs_to_one_heading() {
    let mut seen: Vec<&str> = Vec::new();

    for (heading, keys) in SETTING_GROUPS {
        assert!(
            !keys.is_empty(),
            "the heading `{heading}` lists no settings"
        );

        for key in *keys {
            assert!(
                !seen.contains(key),
                "`{key}` is listed under more than one heading"
            );
            seen.push(key);
        }
    }
}

/// The defaults the tray marks are the ones the app starts at: a picture, a drawing and a
/// design document are drawn over the squares, a specimen and a texture over a white page,
/// and the placement, the two delays and the volume start where the menu says.
#[test]
fn the_defaults_the_tray_marks_are_the_ones_the_app_starts_at() {
    let config = AppConfig::default();

    assert_eq!(config.image_background, DEFAULT_IMAGE_BACKGROUND);
    assert_eq!(config.vector_background, DEFAULT_VECTOR_BACKGROUND);
    assert_eq!(config.design_background, DEFAULT_DESIGN_BACKGROUND);
    assert_eq!(config.image_background, TransparentBackground::Checkerboard);

    assert_eq!(config.font_background, DEFAULT_FONT_BACKGROUND);
    assert_eq!(config.font_background, TransparentBackground::White);
    assert_eq!(config.dds_background, DEFAULT_DDS_BACKGROUND);
    assert_eq!(config.dds_background, TransparentBackground::White);
    assert_eq!(config.html_background, DEFAULT_HTML_BACKGROUND);
    assert_eq!(config.html_background, TransparentBackground::White);

    assert_eq!(config.avoid_mode, DEFAULT_AVOID_MODE);
    assert_eq!(config.avoid_mode, AvoidMode::Filename);
    assert_eq!(config.follow_cursor, DEFAULT_FOLLOW_CURSOR);
    assert!(
        !config.follow_cursor,
        "a preview is placed at its best position"
    );

    assert_eq!(config.hover_delay_ms, DEFAULT_HOVER_DELAY_MS);
    assert_eq!(config.hover_delay_ms, 0);
    assert_eq!(
        config.same_file_rehover_delay_ms,
        DEFAULT_SAME_FILE_REHOVER_DELAY_MS
    );
    assert_eq!(config.same_file_rehover_delay_ms, 200);
    assert_eq!(config.tick_ms, DEFAULT_TICK_MS);
    assert_eq!(config.tick_ms, 15, "the loop looks once a system tick");
    assert_eq!(config.video_volume, DEFAULT_VIDEO_VOLUME);
    assert_eq!(config.video_volume, 0, "a hover never makes a sound");
    assert_eq!(
        config.text_show_extensionless,
        DEFAULT_TEXT_SHOW_EXTENSIONLESS
    );
    assert!(
        !config.text_show_extensionless,
        "extensionless files are not previewed by default"
    );
    assert_eq!(
        config.text_dont_preview_secrets,
        DEFAULT_TEXT_DONT_PREVIEW_SECRETS
    );
    assert!(
        config.text_dont_preview_secrets,
        "secret files are not previewed by default"
    );
}

/// The settings reset puts every setting back where this build starts it, and the lists
/// are not settings: what a user has made of one is theirs, so the lists are moved out of
/// the way and put back exactly as they were.
#[test]
fn the_settings_reset_leaves_the_extension_lists_alone() {
    let mut config = AppConfig {
        image_cache_mb: 16,
        document_cache_mb: 2048,
        preview_enabled: false,
        image_extensions: lists::sanitize_extension_list("png,dng"),
        ..Default::default()
    };

    config.text_names.push("notes".to_string());

    let image = config.image_extensions.clone();
    let names = config.text_names.clone();

    config.reset_to_recommended();

    assert_eq!(
        config.image_cache_mb, DEFAULT_IMAGE_CACHE_MB,
        "the cache this release moved is the release's to move"
    );
    assert_eq!(config.document_cache_mb, DEFAULT_DOCUMENT_CACHE_MB);
    assert!(config.preview_enabled);
    assert_eq!(
        config.image_extensions, image,
        "and the lists stay the user's"
    );
    assert_eq!(config.text_names, names);
}

/// The lists reset is the other half and the whole of what it does: an edited list is the
/// built-in one again, and no setting moves.
#[test]
fn the_lists_reset_restores_the_built_in_lists_alone() {
    let mut config = AppConfig {
        image_cache_mb: 16,
        image_extensions: lists::sanitize_extension_list("png,dng"),
        ebook_extensions: Vec::new(),
        ..Default::default()
    };

    config.reset_extension_lists();

    assert_eq!(
        config.image_extensions,
        lists::sanitize_extension_list(lists::DEFAULT_IMAGE_EXTENSIONS)
    );
    assert_eq!(
        config.ebook_extensions,
        crate::formats::text_formats::sanitize_extension_list(lists::DEFAULT_EBOOK_EXTENSIONS),
        "a list emptied by hand is a list this puts back"
    );
    assert_eq!(config.image_cache_mb, 16, "and nothing else was touched");
}

/// What the two reset rows are offered on, and what the question each of them asks is
/// written from: the difference between the configuration and the one this build
/// recommends, named by the keys the file writes it under.
#[test]
fn a_configuration_at_the_recommended_values_has_nothing_apart() {
    let config = AppConfig::default();

    assert!(config.settings_apart_from_recommended().is_empty());
    assert!(config.lists_apart_from_built_in().is_empty());
}

#[test]
fn the_differences_are_named_by_the_keys_the_file_writes() {
    let config = AppConfig {
        image_cache_mb: 16,
        image_extensions: lists::sanitize_extension_list("png,dng"),
        ..Default::default()
    };

    assert_eq!(
        config.settings_apart_from_recommended(),
        vec![(
            "image_cache_mb".to_string(),
            "16".to_string(),
            DEFAULT_IMAGE_CACHE_MB.to_string(),
        )]
    );
    assert_eq!(
        config.lists_apart_from_built_in(),
        vec!["image".to_string()],
        "the section the edit sits under, and only that one"
    );
}

/// A switch is a reason to offer a reset like any other setting, and it is named by the key
/// the file writes it under: the update switches are on the `System` submenu, which is a menu
/// item rather than a file, and a hand edit of one is a difference like any other.
#[test]
fn a_switch_of_the_updates_is_named_by_the_key_the_file_writes() {
    let config = AppConfig {
        silent_auto_update: true,
        ..Default::default()
    };

    assert_eq!(
        config.settings_apart_from_recommended(),
        vec![(
            "silent_auto_update".to_string(),
            "true".to_string(),
            DEFAULT_SILENT_AUTO_UPDATE.to_string(),
        )]
    );
}

/// Whether a preview is made in a browse dialog is on where the app starts — a dialog is a listing the
/// shell draws its own rows in — and a file that says nothing about it is read as that same on, so a
/// file written before the switch existed keeps previewing in a dialog. Off is a value of the file's
/// own, and it is a value the file writes back.
#[test]
fn the_browse_dialog_switch_is_on_until_the_file_says_otherwise() {
    let config = AppConfig::default();
    assert_eq!(
        config.browse_dialog_preview_enabled,
        DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED
    );
    assert!(
        config.browse_dialog_preview_enabled,
        "a fresh configuration previews a file where a browse dialog is showing"
    );

    let mut ini = written_file();
    ini.set(
        CONFIG_SECTION,
        "browse_dialog_preview_enabled",
        Some("false".to_string()),
    );
    let read = read_file(&mut ini);
    assert!(
        !read.browse_dialog_preview_enabled,
        "`false` in the file is a dialog no preview is made in"
    );

    // And it is written back as the file said: the switch is a setting, so a save keeps it.
    let file = super::persistence::ConfigFileAsItWas::take();
    read.save();
    assert_eq!(
        fs::read_to_string(&file.path)
            .expect("the file a save writes")
            .lines()
            .find(|line| line.starts_with("browse_dialog_preview_enabled")),
        Some("browse_dialog_preview_enabled=false"),
        "and a save writes the switch the way it is set"
    );
    assert!(
        !AppConfig::load().browse_dialog_preview_enabled,
        "which the next start reads back off the file"
    );

    // A file written before the switch existed says nothing about it, and saying nothing is the
    // switch left where it starts.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    assert!(read_file(&mut ini).browse_dialog_preview_enabled);
}

/// Whether a preview is made in **voidtools Everything**'s results is on where the app starts — a
/// results list is a listing of files like any other — and a file that says nothing about it is read as
/// that same on, so a file written before the switch existed keeps previewing in Everything. Off is a
/// value of the file's own, and it is a value the file writes back.
#[test]
fn the_everything_switch_is_on_until_the_file_says_otherwise() {
    let config = AppConfig::default();
    assert_eq!(config.everything_previews, DEFAULT_EVERYTHING_PREVIEWS);
    assert!(
        config.everything_previews,
        "a fresh configuration previews a file where Everything is showing its results"
    );

    let mut ini = written_file();
    ini.set(
        CONFIG_SECTION,
        "everything_previews",
        Some("false".to_string()),
    );
    let read = read_file(&mut ini);
    assert!(
        !read.everything_previews,
        "`false` in the file is a results list no preview is made in"
    );

    // And it is written back as the file said: the switch is a setting, so a save keeps it.
    let file = super::persistence::ConfigFileAsItWas::take();
    read.save();
    assert_eq!(
        fs::read_to_string(&file.path)
            .expect("the file a save writes")
            .lines()
            .find(|line| line.starts_with("everything_previews")),
        Some("everything_previews=false"),
        "and a save writes the switch the way it is set"
    );
    assert!(
        !AppConfig::load().everything_previews,
        "which the next start reads back off the file"
    );

    // A file written before the switch existed says nothing about it, and saying nothing is the
    // switch left where it starts.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    assert!(read_file(&mut ini).everything_previews);
}

/// Whether a preview is made in a **Q-Dir** pane is on where the app starts — a pane is a listing of files
/// like any other — and a file that says nothing about it is read as that same on, so a file written before
/// the switch existed keeps previewing in Q-Dir. Off is a value of the file's own, and it is a value the
/// file writes back.
#[test]
fn the_q_dir_switch_is_on_until_the_file_says_otherwise() {
    let config = AppConfig::default();
    assert_eq!(config.q_dir_previews, DEFAULT_Q_DIR_PREVIEWS);
    assert!(
        config.q_dir_previews,
        "a fresh configuration previews a file where Q-Dir is showing its panes"
    );

    let mut ini = written_file();
    ini.set(CONFIG_SECTION, "q_dir_previews", Some("false".to_string()));
    let read = read_file(&mut ini);
    assert!(
        !read.q_dir_previews,
        "`false` in the file is a Q-Dir pane no preview is made in"
    );

    // And it is written back as the file said: the switch is a setting, so a save keeps it.
    let file = super::persistence::ConfigFileAsItWas::take();
    read.save();
    assert_eq!(
        fs::read_to_string(&file.path)
            .expect("the file a save writes")
            .lines()
            .find(|line| line.starts_with("q_dir_previews")),
        Some("q_dir_previews=false"),
        "and a save writes the switch the way it is set"
    );
    assert!(
        !AppConfig::load().q_dir_previews,
        "which the next start reads back off the file"
    );

    // A file written before the switch existed says nothing about it, and saying nothing is the
    // switch left where it starts.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    assert!(read_file(&mut ini).q_dir_previews);
}

/// Whether a preview is made in a **rustyfiles** window is on where the app starts, and a file that
/// says nothing about it is read as that same on; off is a value of the file's own and is written
/// back. **Arke** is the same, and the generic **GPUI App** switch is off where the app starts, so a
/// file that says nothing about it keeps pointing UI Automation at named GPUI windows only.
#[test]
fn the_rustyfiles_arke_and_gpui_switches_start_where_they_should() {
    let config = AppConfig::default();
    assert_eq!(config.rustyfiles_previews, DEFAULT_RUSTYFILES_PREVIEWS);
    assert_eq!(config.arke_previews, DEFAULT_ARKE_PREVIEWS);
    assert_eq!(config.gpui_app_previews, DEFAULT_GPUI_APP_PREVIEWS);
    assert!(config.rustyfiles_previews, "rustyfiles is on by default");
    assert!(config.arke_previews, "Arke is on by default");
    assert!(
        !config.gpui_app_previews,
        "the generic GPUI switch is off by default"
    );

    for (key, default) in [
        ("rustyfiles_previews", DEFAULT_RUSTYFILES_PREVIEWS),
        ("arke_previews", DEFAULT_ARKE_PREVIEWS),
        ("gpui_app_previews", DEFAULT_GPUI_APP_PREVIEWS),
    ] {
        let mut ini = written_file();
        ini.set(CONFIG_SECTION, key, Some((!default).to_string()));
        let read = read_file(&mut ini);
        let got = match key {
            "rustyfiles_previews" => read.rustyfiles_previews,
            "arke_previews" => read.arke_previews,
            _ => read.gpui_app_previews,
        };
        assert_eq!(got, !default, "`{key}` in the file is read back as written");

        let file = super::persistence::ConfigFileAsItWas::take();
        read.save();
        let written = fs::read_to_string(&file.path).expect("the file a save writes");
        assert!(
            written
                .lines()
                .any(|line| line == format!("{key}={}", !default)),
            "a save writes `{key}` the way it is set"
        );
    }

    // A file written before the switches existed says nothing about them, and saying nothing is each
    // switch left where it starts.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    let read = read_file(&mut ini);
    assert!(read.rustyfiles_previews);
    assert!(read.arke_previews);
    assert!(!read.gpui_app_previews);
}

/// Whether an update a check finds is put on without asking is the user's to switch on: a fresh
/// configuration checks for one and installs nothing, which is what a row above the `System`
/// submenu is for.
#[test]
fn silent_auto_update_is_off_until_the_file_says_otherwise() {
    let config = AppConfig::default();
    assert_eq!(config.silent_auto_update, DEFAULT_SILENT_AUTO_UPDATE);
    assert!(
        !config.silent_auto_update,
        "a fresh configuration installs nothing unasked"
    );

    let mut ini = written_file();
    ini.set(
        CONFIG_SECTION,
        "silent_auto_update",
        Some("true".to_string()),
    );
    assert!(read_file(&mut ini).silent_auto_update);

    // A file written before the switch existed says nothing about it, and saying nothing is
    // the switch left where it starts.
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "check_for_updates",
        Some("true".to_string()),
    );
    assert!(!read_file(&mut ini).silent_auto_update);
}

/// The period the checks wait is a number of hours the file names, one setting for both update
/// switches: `0` is read as the shortest period rather than as a check on every opening, and a
/// number past the ceiling is the ceiling.
#[test]
fn the_check_interval_is_hours_the_file_names() {
    let config = AppConfig::default();
    assert_eq!(config.update_check_hours, DEFAULT_UPDATE_CHECK_HOURS);
    assert_eq!(DEFAULT_UPDATE_CHECK_HOURS, 6);
    assert_eq!(MIN_UPDATE_CHECK_HOURS, 1);
    assert_eq!(MAX_UPDATE_CHECK_HOURS, 168);

    let mut ini = written_file();
    ini.set(CONFIG_SECTION, "update_check_hours", Some("24".to_string()));
    assert_eq!(read_file(&mut ini).update_check_hours, 24);

    for (written, read) in [
        ("0", MIN_UPDATE_CHECK_HOURS),
        ("9999", MAX_UPDATE_CHECK_HOURS),
    ] {
        let mut ini = written_file();
        ini.set(
            CONFIG_SECTION,
            "update_check_hours",
            Some(written.to_string()),
        );
        assert_eq!(
            read_file(&mut ini).update_check_hours,
            read,
            "a period out of range is the edge of it, not a longer one: {written}"
        );
    }

    // A file written before the setting existed says nothing about it, and saying nothing is the
    // period left where it starts.
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "check_for_updates",
        Some("true".to_string()),
    );
    assert_eq!(
        read_file(&mut ini).update_check_hours,
        DEFAULT_UPDATE_CHECK_HOURS
    );
}

#[test]
fn bypass_placement_defaults_false_and_round_trips_ini() {
    let config = AppConfig::default();
    assert_eq!(config.bypass_placement, DEFAULT_BYPASS_PLACEMENT);
    assert!(!config.bypass_placement);

    let mut cfg = AppConfig {
        bypass_placement: true,
        ..AppConfig::default()
    };
    let mut ini = cfg.to_ini();
    assert_eq!(
        ini.get(CONFIG_SECTION, "bypass_placement").as_deref(),
        Some("true")
    );
    assert!(read_file(&mut ini).bypass_placement);

    cfg.bypass_placement = false;
    let mut ini = cfg.to_ini();
    assert!(!read_file(&mut ini).bypass_placement);

    let mut empty = Ini::new();
    assert!(!read_file(&mut empty).bypass_placement);
}

#[test]
fn custom_preview_enabled_defaults_true_round_trips_and_resets() {
    use super::super::defaults::DEFAULT_CUSTOM_PREVIEW_ENABLED;

    let config = AppConfig::default();
    assert_eq!(
        config.custom_preview_enabled,
        DEFAULT_CUSTOM_PREVIEW_ENABLED
    );
    assert!(config.custom_preview_enabled);

    let mut cfg = AppConfig {
        custom_preview_enabled: false,
        ..AppConfig::default()
    };
    let mut ini = cfg.to_ini();
    assert_eq!(
        ini.get(CONFIG_SECTION, "custom_preview_enabled").as_deref(),
        Some("false")
    );
    assert!(!read_file(&mut ini).custom_preview_enabled);

    cfg.custom_preview_enabled = true;
    let mut ini = cfg.to_ini();
    assert!(read_file(&mut ini).custom_preview_enabled);

    // Missing key defaults to true.
    let mut empty = Ini::new();
    assert!(read_file(&mut empty).custom_preview_enabled);

    // Reset restores true while preserving presets.
    cfg.custom_preview_enabled = false;
    cfg.reset_to_recommended();
    assert!(cfg.custom_preview_enabled);
}

/// The global exclusion list is one hand-edited setting under a heading of its own, read and
/// written through the archive list's rule so a dotted compound name works there too.
#[test]
fn excluded_extensions_is_a_global_sanitised_list_under_its_own_heading() {
    let config = AppConfig::default();
    assert!(config.excluded_extensions.is_empty());
    assert_eq!(
        config
            .to_ini()
            .get(CONFIG_SECTION, "excluded_extensions")
            .as_deref(),
        Some("")
    );

    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "excluded_extensions",
        Some(" .ZIP , zip,,tar.gz,not an extension!,docx".to_string()),
    );
    let config = read_file(&mut ini);
    assert_eq!(config.excluded_extensions, vec!["zip", "tar.gz", "docx"]);
    assert_eq!(
        config
            .to_ini()
            .get(CONFIG_SECTION, "excluded_extensions")
            .as_deref(),
        Some("zip,tar.gz,docx")
    );
    assert!(config.excludes(std::path::Path::new(r"C:\downloads\release.ZIP")));
    assert!(config.excludes(std::path::Path::new(r"C:\downloads\sources.tar.gz")));
    assert!(!config.excludes(std::path::Path::new(r"C:\downloads\report.pdf")));

    // The user's own spelling is accepted on read, and the key the app writes is its own.
    let mut alias = Ini::new();
    alias.set(CONFIG_SECTION, "exclude_extensions", Some("zip".into()));
    let config = read_file(&mut alias);
    assert_eq!(config.excluded_extensions, vec!["zip"]);
    assert_eq!(
        config
            .to_ini()
            .get(CONFIG_SECTION, "excluded_extensions")
            .as_deref(),
        Some("zip")
    );
    assert!(config
        .to_ini()
        .get(CONFIG_SECTION, "exclude_extensions")
        .is_none());

    // A file written before the key existed keeps the empty default; the key is one the app
    // writes, so the file is one to write out again with it.
    let mut older = written_file();
    older.set(CONFIG_SECTION, "excluded_extensions", None);
    let older_config = read_file(&mut older);
    assert!(older_config.excluded_extensions.is_empty());
    assert!(
        older_config.differs(&older),
        "a file without the key does not say what the app is using"
    );

    // The list is the user's own, like the extension lists and the presets, so a settings
    // reset carries it across rather than clearing it and the reset dialog does not offer it.
    let mut preserved = AppConfig {
        excluded_extensions: vec!["zip".into()],
        ..AppConfig::default()
    };
    assert!(!preserved
        .settings_apart_from_recommended()
        .iter()
        .any(|(key, ..)| key == "excluded_extensions"));
    preserved.reset_to_recommended();
    assert_eq!(preserved.excluded_extensions, vec!["zip"]);

    let written = ordered_text(&AppConfig::default().to_ini());
    let custom = written
        .find("; Custom Preview\n")
        .expect("the custom preview heading");
    let exclusions = written
        .find("; Exclusions\n")
        .expect("the exclusion list has its own heading");
    let archive = written.find("\n[archive]\n").expect("the archive list");
    let audio = written.find("\n[audio]\n").expect("the audio list");
    assert!(
        custom < exclusions && exclusions < archive && archive < audio,
        "Exclusions follows Custom Preview and stands before the list sections, [audio] included"
    );
    let group = &written[exclusions..archive];
    assert_eq!(
        group
            .lines()
            .filter(|line| !line.is_empty() && !line.starts_with(';'))
            .collect::<Vec<_>>(),
        vec!["excluded_extensions="],
        "the heading holds the one key and nothing else"
    );
}
