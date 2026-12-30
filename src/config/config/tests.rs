use super::*;

/// Test reader mirroring the config parse path: runs migration (`apply_pending`, discarding
/// `Ahead`), repairs older lists, then applies the INI to a fresh `AppConfig::default()`.
/// GOTCHA: unlike `AppConfig::load` it does not check headings, repair the stranded pin gate, or
/// reset unavailable engine choices.
fn read_file(ini: &mut Ini) -> AppConfig {
    let stated = migrate::Stated::of(ini);
    let _ = migrate::apply_pending(ini, stated);

    lists::repair_older_lists(ini);

    let mut config = AppConfig::default();
    config.apply_ini(ini);
    config
}

/// In-memory counterpart of a file `save` writes from `AppConfig::default()`: every key in
/// `AppConfig::default().to_ini()`, including both stamps. Tests mutate one key of it.
fn written_file() -> Ini {
    let mut ini = Ini::new();
    for (section, keys) in AppConfig::default().to_ini().get_map_ref() {
        for (key, value) in keys {
            ini.set(section, key, value.clone());
        }
    }

    ini
}

/// Same as `written_file` minus the sections named in `new_sections`, modelling a file written
/// before those list sections existed (callers pass `lists::FFMPEG.section`). A missing section
/// is how a file without a whole list is represented for the tests; `AppConfig::to_ini` always
/// emits that section, so `differs` reports the file as needing a write.
/// GOTCHA: unlike `src/config/config/tests/migration.rs::file_before_this_build`, keeps both
/// version stamps.
fn written_file_before_this_build(new_sections: &[&str]) -> Ini {
    let mut ini = Ini::new();
    for (section, keys) in AppConfig::default().to_ini().get_map_ref() {
        if new_sections.contains(&section.as_str()) {
            continue;
        }

        for (key, value) in keys {
            ini.set(section, key, value.clone());
        }
    }

    ini
}

mod extension_lists;
mod migration;
mod persistence;
mod scales;
mod settings;
