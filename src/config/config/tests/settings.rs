use super::*;

/// `toggle_key` read path, same rule as `pin_key`: default `"f7"` (`DEFAULT_TOGGLE_KEY`).
/// CONTRACT: non-blank value stored trimmed and unvalidated (unknown spellings kept for
/// `src/shell/key_input.rs::key_to_vk`); blank/whitespace-only value ignored, so the default
/// stands.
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

/// `spinner_delay_ms` read path; UNIT: milliseconds.
/// CONTRACT: default `250` (`DEFAULT_SPINNER_DELAY_MS`); `0` valid (spinner shows with the
/// load); values above `MAX_SPINNER_DELAY_MS` clamp to it (`sanitize_spinner_delay_ms`).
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

/// `engine_give_up_seconds` read path; UNIT: seconds.
/// CONTRACT: default `60` (`DEFAULT_ENGINE_GIVE_UP_SECS`), one bound for every converter
/// engine; `sanitize_engine_give_up_secs` clamps to
/// `MIN_ENGINE_GIVE_UP_SECS..=MAX_ENGINE_GIVE_UP_SECS` (`1..=3600`), so `0` -> `1`.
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

/// `pin_zoom_bounce_ms` (phase-1 return swing of a pin brought within a zoom notch of fit)
/// read path; UNIT: milliseconds.
/// CONTRACT: default `100` (`DEFAULT_PIN_ZOOM_BOUNCE_MS`); `0` disables the bounce; values
/// above `MAX_PIN_ZOOM_BOUNCE_MS` clamp to it (`sanitize_pin_zoom_bounce_ms`).
/// GOTCHA: retired aliases `pin_bounce_ms` / `zoom_bounce_ms` are read only when the primary
/// key is absent and dropped on rewrite (`differs`), since `to_ini` writes only the new key.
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

    // Retired aliases: read when `pin_zoom_bounce_ms` is absent; `to_ini` writes only the new key.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "zoom_bounce_ms", Some("350".to_string()));
    assert_eq!(read_file(&mut ini).pin_zoom_bounce_ms, 350);

    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "pin_bounce_ms", Some("300".to_string()));
    assert_eq!(read_file(&mut ini).pin_zoom_bounce_ms, 300);
}

/// `pin_zoom_bounce_gate`, `pin_zoom_bounce_speed_ms`, `pin_zoom_bounce_power` read paths.
/// CONTRACT: gate default `true`; speed UNIT ms, default `0` (disables phase-2 overshoot),
/// clamped `<= MAX_PIN_ZOOM_BOUNCE_SPEED_MS` (`5000`); power UNIT fraction of pan offset,
/// default `0.04`, `sanitize_pin_zoom_bounce_power` maps non-finite/negative -> `0.0` and
/// reads values `> 1.0` as percent (`5` -> `0.05`), then clamps `0.0..=1.0`.
/// GOTCHA: retired aliases are read only when the primary key is absent and dropped on
/// rewrite (`differs`): gate <- `pin_zoom_bounce_enabled`, `pin_bounce_gate`,
/// `pin_bounce_enabled`, `bounce_gate`; speed <- `pin_zoom_bounce_snap_ms`,
/// `pin_bounce_speed_ms`, `bounce_speed_ms`, `bounce_ms`; power <- `pin_bounce_power`,
/// `pin_zoom_bounce_past`, `bounce_power`.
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

    // GOTCHA: `sanitize_pin_zoom_bounce_power` reads a value `> 1.0` as percent (`5` -> `0.05`).
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "pin_zoom_bounce_power",
        Some("5".to_string()),
    );
    assert!((read_file(&mut ini).pin_zoom_bounce_power - 0.05).abs() < 1e-4);

    // Retired aliases: read when the primary keys are absent and dropped on rewrite.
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

/// `audio_mark_offset_y` read path; UNIT: logical pixels, default `0.0`
/// (`DEFAULT_AUDIO_MARK_OFFSET_Y`).
/// CONTRACT: `sanitize_audio_mark_offset_y` maps non-finite to default and clamps to
/// `MIN_AUDIO_MARK_OFFSET_Y..=MAX_AUDIO_MARK_OFFSET_Y` (`-100.0..=100.0`).
/// GOTCHA: retired aliases are checked in order when the primary key is absent
/// (`audio_mark_vertical_offset`, `audio_mark_y_offset`, `audio_mark_vertical_alignment`),
/// first parseable wins, and `differs` rewrites without them.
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

    // Clamping: values past the bounds become `MAX_AUDIO_MARK_OFFSET_Y` / `MIN_AUDIO_MARK_OFFSET_Y`.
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

/// `ordered_text` contract: `[settings]` first, keys grouped under `; <heading>` in
/// `SETTING_GROUPS` order (tray-menu order), keys sorted alphabetically inside each heading;
/// list sections follow, sorted by section name.
/// WHY: `configparser::ini::Ini` hash-map order would reshuffle a hand-edited file.
/// XREF: `src/config/config/settings_io.rs::ordered_text`, `SETTING_GROUPS`.
#[test]
fn the_settings_are_written_under_the_headings_the_tray_lists_them_under() {
    let mut ini = Ini::new();
    // Inserted out of heading order and key order: output proves the writer's order, not
    // insertion order.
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

/// `SETTING_GROUPS` order contract: `; Performance` (caches/budget) precedes `; Engine`
/// (`office_engine`, `office_engine_idle`, `webview_idle`, `webview_pdf_idle`), then
/// `; Advanced`.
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

    // INVARIANT: headings this build wrote compare clean (`headings_are_old` false), so the
    // watcher reload does not rewrite the file it just read.
    assert!(
        !headings_are_old(&written),
        "a file this build wrote needs nothing done to it"
    );
}

/// `headings_are_old` contract: known `; <heading>` lines missing, repeated or out of
/// `SETTING_GROUPS` order flag an old grouping; headings are comments only, so settings read
/// identically and the rewrite (`save` -> `ordered_text`) fixes only the heading text.
#[test]
fn a_file_written_before_the_settings_were_regrouped_is_written_again() {
    let written = ordered_text(&AppConfig::default().to_ini());

    // Old grouping: no `; Engine` heading (engine keys sat among caches/budget) -> stale.
    let older = written.replace("; Engine\n", "");
    assert!(
        headings_are_old(&older),
        "a file with no heading for the engines is one to write again"
    );

    // All headings present but reordered (`; Engine` before `; Performance`) -> stale.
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

    // GOTCHA: `headings_are_old` trims trailing whitespace, so CRLF line endings compare
    // clean and do not force a rewrite.
    assert!(
        !headings_are_old(&written.replace('\n', "\r\n")),
        "a heading is not read by the line ending it happens to have"
    );

    // Headings are comments: the old text still yields the same settings, so fixing the
    // grouping needs no migration.
    let mut read_back = Ini::new();
    assert!(read_back.read(older).is_ok());
    assert_eq!(
        read_back.get(CONFIG_SECTION, "office_engine"),
        Some("microsoft_office".to_string())
    );
}

/// INVARIANT: `SETTING_GROUPS` is an exact partition of the `[settings]` keys
/// `AppConfig::to_ini` writes — every key named in a group, no extra keys (uniqueness is
/// checked by `every_setting_belongs_to_one_heading`).
/// WHY: `ordered_text` writes headings from this table, so a written key missing here lands
/// under `; Ungrouped`, while a phantom key leaves a heading `ordered_text` never emits and
/// `headings_are_old` then always expects, forcing a rewrite on every load.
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

/// CONTRACT: `ordered_text` output (headings, blank lines, sorted keys) parses back through
/// `Ini::read` with every `[settings]` and list value unchanged.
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

/// `ordered_text` fallback: a `[settings]` key `SETTING_GROUPS` does not name is written last
/// in the section under `; Ungrouped` (sorted), never dropped or folded into an unrelated
/// heading.
/// WHY: a key added to `to_ini`/`save` and forgotten in the table stays visible in the file.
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

/// INVARIANT: `SETTING_GROUPS` has no empty heading and lists each key exactly once (a
/// duplicate would be emitted under both headings by `ordered_text`).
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

/// CONTRACT: `AppConfig::default()` equals the tray's checked defaults: `Checkerboard` for
/// image/vector/design; `White` for font/dds/html; `AvoidMode::Filename`,
/// `follow_cursor = false` (best position); `hover_delay_ms = 0`,
/// `same_file_rehover_delay_ms = 200`, `tick_ms = 15`; `video_volume = 0`;
/// `text_show_extensionless = false`, `text_dont_preview_secrets = true`.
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

/// `reset_to_recommended` contract: every setting returns to `AppConfig::default()`, except
/// user-owned data carried across — extension lists (`lists::held`/`lists::put`),
/// `custom_presets`, `excluded_extensions`, `is_first_run`, `run_as_administrator`.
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

/// `reset_extension_lists` contract: every `LIST` row
/// (`src/formats/lists/list_store.rs::LISTS`) returns to its built-in entries; no other
/// setting or preset changes.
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

/// `settings_apart_from_recommended` / `lists_apart_from_built_in` are both the enable
/// condition of the two reset rows and the change list of each confirm dialog
/// (`src/shell/tray/menus.rs`, `src/shell/tray/commands/setters.rs`,
/// `src/app/dialogs.rs::confirm_reset_settings`).
/// GOTCHA: settings diff omits `run_as_administrator` and `excluded_extensions` (reset keeps
/// them); lists diff also names `[custom:*]` preset sections though only `LIST` rows reset.
#[test]
fn a_configuration_at_the_recommended_values_has_nothing_apart() {
    let config = AppConfig::default();

    assert!(config.settings_apart_from_recommended().is_empty());
    assert!(config.lists_apart_from_built_in().is_empty());
}

/// CONTRACT: differences are named by `config.ini` keys/section names (`image_cache_mb`, list
/// section `image`), with `now`/`recommended` in `to_ini` string spellings.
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

/// A boolean switch is a setting like any other: `silent_auto_update` (`System` submenu) set
/// away from its default is reported under its file key in `settings_apart_from_recommended`,
/// so it enables the reset row and appears in the confirm dialog.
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

/// `browse_dialog_preview_enabled` (Common Item Dialogs: `Ctrl+O`, `Save As`, folder pick):
/// default `true` (`DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED`); missing key keeps default, so
/// pre-switch files still preview in a dialog.
/// CONTRACT: `false` is read, written back by `save` (`browse_dialog_preview_enabled=false`),
/// and reloaded by `AppConfig::load`.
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

    // Contract: `save` writes the non-default switch back to the file.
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

    // Pre-switch file (key absent): default on stands.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    assert!(read_file(&mut ini).browse_dialog_preview_enabled);
}

/// `everything_previews` (`voidtools Everything` result lists): default `true`
/// (`DEFAULT_EVERYTHING_PREVIEWS`); missing key keeps default.
/// CONTRACT: `false` is read, written back by `save` (`everything_previews=false`), and
/// reloaded by `AppConfig::load`.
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

    // Contract: `save` writes the non-default switch back to the file.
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

    // Pre-switch file (key absent): default on stands.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    assert!(read_file(&mut ini).everything_previews);
}

/// `q_dir_previews` (Q-Dir panes): default `true` (`DEFAULT_Q_DIR_PREVIEWS`); missing key
/// keeps default.
/// CONTRACT: `false` is read, written back by `save` (`q_dir_previews=false`), and reloaded
/// by `AppConfig::load`.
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

    // Contract: `save` writes the non-default switch back to the file.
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

    // Pre-switch file (key absent): default on stands.
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    assert!(read_file(&mut ini).q_dir_previews);
}

/// `rustyfiles_previews` / `arke_previews` default `true` (`DEFAULT_RUSTYFILES_PREVIEWS`,
/// `DEFAULT_ARKE_PREVIEWS`); `gpui_app_previews` (generic GPUI windows) default `false`
/// (`DEFAULT_GPUI_APP_PREVIEWS`, leaving only named GPUI managers matched).
/// CONTRACT: each key round-trips its non-default through `read_file` / `save`; missing key
/// keeps the default.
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

    // Missing keys keep their defaults (pre-switch file).
    let mut ini = Ini::new();
    ini.set(CONFIG_SECTION, "preview_enabled", Some("true".to_string()));
    let read = read_file(&mut ini);
    assert!(read.rustyfiles_previews);
    assert!(read.arke_previews);
    assert!(!read.gpui_app_previews);
}

/// `silent_auto_update` default `false` (`DEFAULT_SILENT_AUTO_UPDATE`): a fresh configuration
/// checks for updates (`check_for_updates` default `true`) but installs nothing unasked; a
/// found update is offered on the row above the `System` submenu.
/// CONTRACT: `true` reads back from the file; missing key keeps `false`.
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

    // Missing key keeps default `false` (pre-switch file).
    let mut ini = Ini::new();
    ini.set(
        CONFIG_SECTION,
        "check_for_updates",
        Some("true".to_string()),
    );
    assert!(!read_file(&mut ini).silent_auto_update);
}

/// `update_check_hours` read path; UNIT: hours.
/// CONTRACT: default `6` (`DEFAULT_UPDATE_CHECK_HOURS`); `sanitize_update_check_hours` clamps
/// to `MIN_UPDATE_CHECK_HOURS..=MAX_UPDATE_CHECK_HOURS` (`1..=168`), so `0` -> `1` (shortest
/// period, not a check on every opening) and `9999` -> `168`.
/// One period governs every check moment (run start, tray-menu open, `TIMER_CHECK`);
/// `silent_auto_update` installs whatever any check finds.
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

    // Missing key keeps default 6 (file written before the setting existed).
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

/// `bypass_placement` default `false` (`DEFAULT_BYPASS_PLACEMENT`); round-trips through
/// `to_ini` / `read_file`; missing key keeps `false`.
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

/// `custom_preview_enabled` default `true` (`DEFAULT_CUSTOM_PREVIEW_ENABLED`); `false`
/// round-trips through `to_ini` / `read_file`; missing key keeps `true`;
/// `reset_to_recommended` restores `true` while preserving presets.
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

    // Missing key keeps default `true`.
    let mut empty = Ini::new();
    assert!(read_file(&mut empty).custom_preview_enabled);

    // `reset_to_recommended` restores default `true` and keeps `custom_presets`.
    cfg.custom_preview_enabled = false;
    cfg.reset_to_recommended();
    assert!(cfg.custom_preview_enabled);
}

/// `excluded_extensions`: hand-edited global deny list under its own `; Exclusions` heading,
/// sanitized by `lists::sanitize_archive_extension_list` (allows dotted compounds such as
/// `tar.gz`), written comma-separated.
/// ORDER: `; Exclusions` is the last `SETTING_GROUPS` heading, after `; Custom Preview` and
/// before the list sections (`[archive]`, `[audio]`, ...).
/// CONTRACT: legacy alias `exclude_extensions` is read when the primary key is absent and
/// dropped on rewrite (`to_ini` writes only the new key); missing key -> empty list, and
/// `differs` then rewrites the file to add `excluded_extensions=`.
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

    // Legacy alias: `exclude_extensions` is read when the primary key is absent; `to_ini`
    // writes only `excluded_extensions`.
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

    // Missing key -> empty default; `differs` true because `to_ini` writes `excluded_extensions=`.
    let mut older = written_file();
    older.set(CONFIG_SECTION, "excluded_extensions", None);
    let older_config = read_file(&mut older);
    assert!(older_config.excluded_extensions.is_empty());
    assert!(
        older_config.differs(&older),
        "a file without the key does not say what the app is using"
    );

    // User-owned data: `reset_to_recommended` keeps it, and `settings_apart_from_recommended`
    // filters it out so the reset dialog does not offer it.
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
