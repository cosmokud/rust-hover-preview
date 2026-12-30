use super::persistence::ConfigFileAsItWas;
use super::*;

use std::fs;

/// Model of a file written before the shape stamps existed: `AppConfig::default().to_ini()`
/// minus the file-shape stamps (`migrate::CURRENT_VERSION_KEY`, `migrate::MIN_READER_KEY`).
fn file_before_this_build() -> Ini {
    let mut ini = Ini::new();
    for (section, keys) in AppConfig::default().to_ini().get_map_ref() {
        for (key, value) in keys {
            if key == migrate::CURRENT_VERSION_KEY || key == migrate::MIN_READER_KEY {
                continue;
            }
            ini.set(section, key, value.clone());
        }
    }

    ini
}

/// Set `[settings] <key>` in `ini` to `value` (models an old or hand-written value a file held).
fn with(ini: &mut Ini, key: &str, value: &str) {
    ini.set(CONFIG_SECTION, key, Some(value.to_string()));
}

/// `migrate::Stated::of` fallbacks: absent `config_version` reads as `migrate::BASE_VERSION`
/// (oldest shape) and absent `min_reader` as `migrate::SELF_MIN_READER` (this build may still
/// write the file). Explicit values are read as stated; `min_reader > SELF_MIN_READER` is ahead
/// of this build.
#[test]
fn a_file_that_says_nothing_about_itself_is_the_oldest_shape() {
    let ini = file_before_this_build();
    let stated = migrate::Stated::of(&ini);

    assert_eq!(stated.version, migrate::BASE_VERSION);
    assert_eq!(stated.min_reader, migrate::SELF_MIN_READER);
    assert!(
        !stated.is_ahead_of_this_build(),
        "a file of the oldest shape is not one a newer build wrote"
    );

    let mut ini = file_before_this_build();
    with(&mut ini, migrate::CURRENT_VERSION_KEY, "9");
    with(&mut ini, migrate::MIN_READER_KEY, "9");

    let stated = migrate::Stated::of(&ini);
    assert_eq!(stated.version, 9);
    assert_eq!(stated.min_reader, 9);
    assert!(
        stated.is_ahead_of_this_build(),
        "a file a build after this one wrote is one this build may read and must not write"
    );
}

/// A default `AppConfig::to_ini()` file carries both current stamps, so `migrate::apply_pending`
/// selects no `migrate::STEPS` entry (`step.from >= stated.version` matches none), writes no
/// stamp, and returns `Applied` with `touched_anything() == false` and empty `keys`.
/// CONTRACT: `AppConfig::load` writes only for a missing file, a taken reset marker, a repair, or
/// `AppConfig::differs`; a file already at this build's shape is left untouched.
#[test]
fn a_file_at_the_shape_of_this_build_has_nothing_to_bring_up() {
    let mut ini = AppConfig::default().to_ini();
    assert_eq!(
        ini.get(CONFIG_SECTION, migrate::CURRENT_VERSION_KEY),
        Some(migrate::CURRENT_VERSION.to_string()),
        "a file this app writes states the shape it is in"
    );

    let stated = migrate::Stated::of(&ini);
    let applied = migrate::apply_pending(&mut ini, stated).expect("a file of this build's own");

    assert!(
        !applied.touched_anything(),
        "there is nothing in a file of this build's own to write"
    );
    assert!(
        applied.keys.is_empty(),
        "and no setting of it was brought up to another value"
    );
}

/// An unstamped file (`file_before_this_build`) runs every `migrate::STEPS` entry from
/// `BASE_VERSION`, is stamped by `stamp_numbers` with `CURRENT_VERSION` and `SELF_MIN_READER`,
/// and reports `stamped`; a second `apply_pending` on the stamped file is a no-op, so old and
/// fresh files converge on one shape.
#[test]
fn an_older_file_is_brought_up_and_stamped() {
    let mut ini = file_before_this_build();
    let stated = migrate::Stated::of(&ini);

    let applied = migrate::apply_pending(&mut ini, stated).expect("a file of an older shape");

    assert!(
        applied.stamped,
        "a file that never carried the numbers of this build is stamped with them"
    );
    assert_eq!(
        ini.get(CONFIG_SECTION, migrate::CURRENT_VERSION_KEY),
        Some(migrate::CURRENT_VERSION.to_string())
    );
    assert_eq!(
        ini.get(CONFIG_SECTION, migrate::MIN_READER_KEY),
        Some(migrate::SELF_MIN_READER.to_string())
    );

    // Re-read with the stamps just written: no step is selected and nothing is stamped again.
    let stated = migrate::Stated::of(&ini);
    let again = migrate::apply_pending(&mut ini, stated).expect("a file of this build's own");
    assert!(
        !again.touched_anything(),
        "one pass brings the file all the way up, so the next read has nothing to do"
    );
}

/// No migration step writes `pin_always_on_top_affect_detached_window` into an older file;
/// absent, it reads as `false` (`DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW`, tray
/// `Pin Mode -> Always on Top -> Shared Across Windows`), so a detached window keeps the
/// always-on-top answer it was detached with
/// (`src/ui/preview_window/pin_lifecycle.rs::pin_always_on_top_for`).
#[test]
fn a_file_without_affect_detached_window_reads_it_off() {
    let mut older = Ini::new();
    for (section, keys) in file_before_this_build().get_map_ref() {
        for (key, value) in keys {
            if key != "pin_always_on_top_affect_detached_window" {
                if let Some(value) = value {
                    older.set(section, key, Some(value.clone()));
                }
            }
        }
    }

    let stated = migrate::Stated::of(&older);
    let applied = migrate::apply_pending(&mut older, stated).expect("an older file");
    assert!(
        !applied
            .keys
            .contains(&"pin_always_on_top_affect_detached_window"),
        "no step gives the new row a value of its own"
    );
    assert!(!read_file(&mut older).pin_always_on_top_affect_detached_window);
}

/// `src/config/config/migrate.rs::STEPS` step 1 -> 2 (`bring_up_the_pin_key`): an unstamped file
/// whose trimmed `pin_key` is exactly `space` or `mouse3` (the values this app wrote when it
/// shipped a single-key default; `mouse3` was unreleased) becomes `mouse3,space` and reports
/// `pin_key` in `Applied::keys`.
/// WHY: users whose build shipped the single-key default gain the middle button without editing
/// the file or resetting every other setting to recommended.
#[test]
fn a_pin_key_this_app_shipped_gains_the_middle_button() {
    for shipped in ["space", "mouse3"] {
        let mut ini = file_before_this_build();
        with(&mut ini, "pin_key", shipped);

        let stated = migrate::Stated::of(&ini);
        let applied = migrate::apply_pending(&mut ini, stated).expect("a file of an older shape");

        assert_eq!(
            ini.get(CONFIG_SECTION, "pin_key"),
            Some("mouse3,space".to_string()),
            "`{shipped}` was a value this app wrote, so the setting is brought up to the pair"
        );
        assert!(
            applied.keys.contains(&"pin_key"),
            "and the change is named, so the file is written and the person is told"
        );
    }
}

/// `bring_up_the_pin_key` compares trimmed values against `SHIPPED_BEFORE` (`"space"`,
/// `"mouse3"`) only: compound bindings (`space,page_down`, `space,mouse3` are examples in
/// `docs/configuration.md`), chords (`ctrl+space`) and other keys (`f7`, `page_down`) are kept
/// verbatim and absent from `Applied::keys`.
#[test]
fn a_pin_key_a_person_wrote_is_left_exactly_as_it_stands() {
    for written in [
        "space,page_down",
        "space,mouse3",
        "mouse3,space",
        "ctrl+space",
        "f7",
        "page_down",
    ] {
        let mut ini = file_before_this_build();
        with(&mut ini, "pin_key", written);

        let stated = migrate::Stated::of(&ini);
        let applied = migrate::apply_pending(&mut ini, stated).expect("a file of an older shape");

        assert_eq!(
            ini.get(CONFIG_SECTION, "pin_key"),
            Some(written.to_string()),
            "`{written}` is nobody else's, and is kept"
        );
        assert!(
            !applied.keys.contains(&"pin_key"),
            "`{written}` is not a setting this build moved"
        );
    }
}

/// `migrate::apply_pending` returns `Err(migrate::Ahead::NewerThanThisBuild { file, build })`
/// without mutating `ini` when `config_version > CURRENT_VERSION`; no step is guessed.
/// GOTCHA: `AppConfig::load` still reads that file's settings via `apply_ini`; write suppression
/// on this path comes from `Stated::is_ahead_of_this_build` (`min_reader`), not from this error
/// alone. `Ahead::says_itself` names both numbers for the stderr message.
#[test]
fn a_file_from_a_newer_build_is_refused_rather_than_read() {
    let mut ini = file_before_this_build();
    with(
        &mut ini,
        migrate::CURRENT_VERSION_KEY,
        &(migrate::CURRENT_VERSION + 1).to_string(),
    );

    let stated = migrate::Stated::of(&ini);
    let refused = match migrate::apply_pending(&mut ini, stated) {
        Err(ahead) => ahead,
        Ok(_) => panic!("a shape this build has no steps for is not guessed at"),
    };

    assert_eq!(
        refused,
        migrate::Ahead::NewerThanThisBuild {
            file: migrate::CURRENT_VERSION + 1,
            build: migrate::CURRENT_VERSION,
        }
    );

    let says = refused.says_itself();
    assert!(
        says.contains(&(migrate::CURRENT_VERSION + 1).to_string())
            && says.contains(&migrate::CURRENT_VERSION.to_string()),
        "the refusal names both versions, since the alternative is settings that revert for a \
         reason nothing on the screen gives: `{says}`"
    );
}

/// Both stamps (`config_version`, `min_reader`) are written by `AppConfig::to_ini` and listed in
/// `src/config/config/settings_io.rs::SETTING_GROUPS` under `Advanced`; `ordered_text` writes any
/// key missing from `SETTING_GROUPS` under `; Ungrouped`, so a missing entry fails this test.
#[test]
fn the_numbers_of_the_file_are_written_and_named_like_every_other_setting() {
    let written = AppConfig::default().to_ini();
    let keys = written
        .get_map_ref()
        .get(CONFIG_SECTION)
        .expect("a settings section");

    for key in [migrate::CURRENT_VERSION_KEY, migrate::MIN_READER_KEY] {
        assert!(keys.contains_key(key), "`{key}` is a key this app writes");
        assert!(
            SETTING_GROUPS.iter().any(|(_, group)| group.contains(&key)),
            "`{key}` is named by a heading, or it is written under `; Ungrouped`"
        );
    }
}

/// `src/config/config/settings_io.rs::file_is_ahead_of_us` is the write guard
/// `AppConfig::save` consults; it re-reads the on-disk file rather than cached state, returns
/// `false` when the file is missing/unreadable or `read_ini` yields `None`, and otherwise returns
/// `Stated::is_ahead_of_this_build`. All writers (tray rows via
/// `src/config/mod.rs::commit_config`, resets, first run, `load`) end at `AppConfig::save`, so one
/// door answers per file.
#[test]
fn a_process_that_has_read_no_file_keeps_its_hands_off_nothing() {
    assert!(
        !settings_io::file_is_ahead_of_us(),
        "a process that has read no file is one with nothing to keep its hands off"
    );
}

/// Today's value `OF_TODAY` (`mouse3,space`) is not in `bring_up_the_pin_key`'s `SHIPPED_BEFORE`:
/// the step runs for every version-1 file and returns `["pin_key"]` on any match even when the
/// written value is identical, so a file already holding today's default must be left alone with
/// no `pin_key` in `Applied::keys`.
#[test]
fn the_step_of_a_pin_key_does_not_name_the_value_of_today() {
    let mut ini = file_before_this_build();
    with(&mut ini, "pin_key", "mouse3,space");

    let stated = migrate::Stated::of(&ini);
    let applied = migrate::apply_pending(&mut ini, stated).expect("a file of an older shape");

    assert!(
        !applied.keys.contains(&"pin_key"),
        "the value this build writes is not a value of the past, so a file holding it is left alone"
    );
}

/// A file with `config_version > CURRENT_VERSION` and `min_reader > SELF_MIN_READER`:
/// `AppConfig::load` refuses migration (`Ahead::NewerThanThisBuild`), still applies the file's
/// settings via `apply_ini` (including a `pin_key` spelling this build does not recognise), and
/// writes nothing, so the file keeps the newer build's bytes.
/// WHY: the downgrade guard; writing this build's view over the file would silently drop keys it
/// cannot name (`src/config/config/migrate.rs` module docs).
#[test]
fn a_start_on_a_file_a_newer_build_wrote_reads_it_and_writes_nothing() {
    let file = ConfigFileAsItWas::take();

    // Simulated newer-build file: current default settings, both stamps above this build's,
    // and a multi-key pin_key spelling this build has no name for.
    let mut ini = AppConfig::default().to_ini();
    with(
        &mut ini,
        migrate::CURRENT_VERSION_KEY,
        &(migrate::CURRENT_VERSION + 1).to_string(),
    );
    with(
        &mut ini,
        migrate::MIN_READER_KEY,
        &(migrate::SELF_MIN_READER + 1).to_string(),
    );
    with(&mut ini, "pin_key", "mouse3,space,page_down");
    let text = ordered_text(&ini);
    fs::write(&file.path, &text).expect("the file a newer build wrote");

    let loaded = AppConfig::load();

    assert_eq!(
        fs::read_to_string(&file.path).expect("the file where it was"),
        text,
        "the start wrote nothing over a file that says it is newer than this build"
    );
    assert_eq!(
        loaded.pin_key, "mouse3,space,page_down",
        "and what the file says is what the app uses, even where it is a spelling of a build this \
         one has no name for"
    );
}

/// `AppConfig::reload_from_disk` (the read path behind the watcher:
/// `src/main.rs::watch_the_configuration` -> `reload_from_disk_keeping_our_own_levels`) reads a
/// file with `config_version > CURRENT_VERSION` and writes nothing: reload has no `save` path, so
/// the disk text is unchanged.
/// GOTCHA: this file bumps only `config_version` (no `min_reader`), so `is_ahead_of_this_build()`
/// is false and the in-memory copy still goes through `repair_older_lists`.
#[test]
fn a_watch_on_a_file_a_newer_build_wrote_reads_it_and_writes_nothing() {
    let file = ConfigFileAsItWas::take();

    let mut ini = AppConfig::default().to_ini();
    with(
        &mut ini,
        migrate::CURRENT_VERSION_KEY,
        &(migrate::CURRENT_VERSION + 1).to_string(),
    );
    let text = ordered_text(&ini);
    fs::write(&file.path, &text).expect("the file a newer build wrote");

    let mut watched = AppConfig::default();
    watched.reload_from_disk();

    assert_eq!(
        fs::read_to_string(&file.path).expect("the file where it was"),
        text,
        "the watcher's own read wrote nothing of its own over the file"
    );
}

/// A file holding `ordered_text(&AppConfig::default().to_ini())` is byte-identical to what
/// `AppConfig::save` writes: `AppConfig::load` finds current headings, a no-op migration, clean
/// lists, no reset markers and `differs` false, so it leaves the file and its mtime untouched
/// (`src/main.rs::watch_the_configuration` keys on mtime to detect manual edits).
#[test]
fn a_start_on_a_file_of_this_builds_own_leaves_it_exactly_as_it_stands() {
    let file = ConfigFileAsItWas::take();

    let text = ordered_text(&AppConfig::default().to_ini());
    fs::write(&file.path, &text).expect("a file this app wrote");

    let _loaded = AppConfig::load();

    assert_eq!(
        fs::read_to_string(&file.path).expect("the file where it was"),
        text,
        "a file holding what this build writes is one there is nothing to write"
    );
}

/// `AppConfig::load` on an unstamped file with `pin_key=space`: `apply_pending` upgrades it to
/// `mouse3,space` and stamps `CURRENT_VERSION`/`SELF_MIN_READER`; `differs` then sees the new
/// value and `load` writes `pin_key=mouse3,space` plus both stamps to disk.
#[test]
fn a_start_brings_up_a_pin_key_an_older_build_shipped() {
    let file = ConfigFileAsItWas::take();

    let mut ini = file_before_this_build();
    with(&mut ini, "pin_key", "space");
    fs::write(&file.path, ordered_text(&ini)).expect("a file an older build wrote");

    let loaded = AppConfig::load();

    assert_eq!(
        loaded.pin_key, "mouse3,space",
        "the setting is the one this build ships, with the middle button the older one did not"
    );

    let written = fs::read_to_string(&file.path).expect("the file where it was");
    assert!(
        written.contains("pin_key=mouse3,space"),
        "and the file was written with it: {written}"
    );
    assert!(
        written.contains(&format!(
            "{}={}",
            migrate::CURRENT_VERSION_KEY,
            migrate::CURRENT_VERSION
        )),
        "beside the shape this build writes, so the next start has nothing to bring up"
    );
}
