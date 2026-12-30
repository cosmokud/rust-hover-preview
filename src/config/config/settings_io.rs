//! `config.ini` I/O: path resolution (roaming / portable / test), deterministic heading-grouped
//! text (`SETTING_GROUPS`, `ordered_text`), read with repairs (`load`, `reload_from_disk`),
//! atomic `save` behind the newer-build write guard, reset markers, and the test-only
//! config-folder guard.

use std::fs;
use std::io::Write;
use std::path::{Path, PathBuf};

use configparser::ini::Ini;

#[cfg(not(test))]
use directories::BaseDirs;

use crate::config::theme_files;
use crate::formats::lists;

use super::migrate;

use super::app_config::AppConfig;
use super::defaults::{sanitize_volume, CONFIG_SECTION, DEFAULT_VIDEO_ENGINE};

/// Levels this process last put on disk by `save`: `(video, audio)`.
/// UNIT: percent, each clamped by `sanitize_volume` (`0..=MAX_VOLUME`).
/// WHY: the watcher reloads the file after this process's own save, when the file still holds a
/// level a knob may have moved past; `reload_from_disk_keeping_our_own_levels` reads this to keep
/// the in-hand level instead of taking the stale file value.
static LAST_WRITTEN_LEVELS: std::sync::Mutex<Option<(u32, u32)>> = std::sync::Mutex::new(None);

/// Copy of `LAST_WRITTEN_LEVELS`: `Some((video, audio))` after a `save` whose staged write
/// succeeded; `None` before one. Poison is recovered via `into_inner`.
pub(crate) fn last_written_levels() -> Option<(u32, u32)> {
    *LAST_WRITTEN_LEVELS
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner())
}

/// Whether the on-disk `config.ini` says a newer build wrote it
/// (`migrate::Stated::is_ahead_of_this_build`: `min_reader > SELF_MIN_READER`): readable, never
/// writable by this build.
///
/// CONTRACT: re-reads the file on every call (`fs::read_to_string` + `read_ini`) instead of
/// caching the answer from the last `load`; another build may overwrite the file between a read
/// and the next write, and every write passes through `AppConfig::save`, which asks here first.
/// Returns `false` when the path is unknown, the file is unreadable, or `read_ini` rejects its
/// text (no non-empty `[settings]`); `load` / `reload_from_disk` decide what such a file means.
/// WHY the extra read is acceptable: `save` is rare (tray row, reset, first run, start), not hot.
pub(crate) fn file_is_ahead_of_us() -> bool {
    let Some(path) = AppConfig::config_path() else {
        return false;
    };
    let Ok(text) = fs::read_to_string(&path) else {
        // Unreadable file: nothing learned here; `read_ini` / `load` decide what it means, and it
        // is not treated as a newer build's file.
        return false;
    };
    let Some(ini) = read_ini(&text) else {
        return false;
    };

    migrate::Stated::of(&ini).is_ahead_of_this_build()
}

/// Heading table for `[settings]`, in tray-menu order: heading name -> keys written under
/// `; <heading>`.
///
/// INVARIANT: every key `AppConfig::to_ini` writes appears here exactly once
/// (`src/config/config/tests/settings.rs::every_setting_the_app_writes_is_one_the_table_names`,
/// `every_setting_belongs_to_one_heading`). A `save` key missing here is written last in the
/// section under `; Ungrouped`; a key named here but absent from a file makes `AppConfig::differs`
/// true, so the next `save` writes it into existing files too.
/// Headings are `;` comment lines only: nothing parses them back. List sections (`[image]`,
/// `[video]`, ...) are real sections after `[settings]`; `[custom:*]` presets are sections too.
/// `Advanced` holds hand-edited settings with no tray row (`config_version` / `min_reader` stamps
/// included).
/// XREF: `ordered_text` writes the headings; `headings_are_old` compares them as text.
pub(super) const SETTING_GROUPS: &[(&str, &[&str])] = &[
    (
        "General",
        &[
            "browse_dialog_preview_enabled",
            "everything_previews",
            "q_dir_previews",
            "rustyfiles_previews",
            "arke_previews",
            "gpui_app_previews",
            "check_for_updates",
            "silent_auto_update",
            "update_check_hours",
            "pin_always_on_top",
            "pin_always_on_top_affect_detached_window",
            "pin_ctrl_right_click_menu",
            "pin_double_click_center",
            "pin_double_click_reset_size",
            "pin_enabled",
            "pin_key",
            "pin_nav_audio",
            "pin_nav_image",
            "pin_nav_others",
            "pin_nav_video",
            "pin_open_key",
            "pin_out_of_focus",
            "pin_out_of_focus_affect_always_on_top",
            "pin_scaling_mode",
            "pin_shortcuts_mode",
            "pin_shortcuts_explorer_only",
            "pin_shortcuts_global_mode",
            "pin_shortcuts_global_mode_affect_always_on_top",
            "pin_shortcuts_prioritize",
            "pin_update_enabled",
            "pin_update_move_to_top",
            "pin_update_on_hover",
            "elevate_hand_offs",
            "preview_enabled",
            "preview_mode",
            "run_as_administrator",
            "run_at_startup",
            "theme",
            "language",
            "toggle_key",
            "toggle_key_target",
        ],
    ),
    // `Pin Mode -> Minimize` submenu: where the pin's minimize button sends a pin. Separate
    // heading because it is what the button does, not how a pin is taken up.
    ("Minimize", &["pin_minimize_to"]),
    (
        "Preview Types",
        &[
            "archive_preview_enabled",
            "audio_preview_enabled",
            "design_preview_enabled",
            "document_preview_enabled",
            "ebook_preview_enabled",
            "font_preview_enabled",
            "image_preview_enabled",
            "f3d_preview_enabled",
            "text_preview_enabled",
            "vector_preview_enabled",
            "video_preview_enabled",
        ],
    ),
    (
        "Text Preview",
        &[
            "markdown_mode",
            "render_html",
            "text_dont_preview_secrets",
            "text_font_scale",
            "text_show_extensionless",
        ],
    ),
    (
        "PDF Preview",
        &["pdf_autofocus", "pdf_full_mode", "solo_pin_mode"],
    ),
    (
        "Metadata",
        &[
            "metadata_c2pa",
            "metadata_exif",
            "metadata_icc",
            "metadata_iptc",
            "metadata_maker_notes",
            "metadata_xmp",
        ],
    ),
    (
        "Timing",
        &[
            "hover_delay_ms",
            "prioritize_keyboard",
            "same_file_rehover_delay_ms",
            "settling_delay_ms",
            "trigger_key",
            "trigger_key_affect_pin_mode",
            "trigger_key_enabled",
            "trigger_key_mode",
        ],
    ),
    ("Placement", &["avoid_mode", "follow_cursor"]),
    (
        "Scaling",
        &[
            "animated_scale",
            "audio_scale",
            "bypass_placement",
            "design_scale",
            "document_scale",
            "ebook_scale",
            "font_scale",
            "model_scale",
            "preview_scale",
            "text_scale",
            "vector_scale",
            "video_scale",
        ],
    ),
    // `Information` submenu: what hover/pin chrome says around the file name. Tray order is
    // `Scaling` -> `Information` -> `Background`.
    (
        "Information",
        &[
            "hover_chrome_bar",
            "hover_chrome_transparency",
            "hover_info_mode",
            "hover_info_panel_horizontal",
            "hover_info_panel_persist_in_pin_mode",
            "hover_info_panel_position",
            "hover_info_panel_vertical",
            "pin_info_mode",
        ],
    ),
    (
        "Background",
        &[
            "dds_background",
            "design_background",
            "font_background",
            "html_background",
            "image_background",
            "vector_background",
            "zoom_background",
        ],
    ),
    (
        "Volume",
        &[
            "audio_loop",
            "audio_seek",
            "audio_volume",
            "normalize_video_volume",
            "normalize_volume",
            "pin_mode_audio_camera_follows",
            "pin_mode_audio_end_of_file",
            "pin_mode_audio_playlist_always_open",
            "pin_mode_audio_seek",
            "pin_mode_audio_shuffle",
            "pin_mode_image_shuffle",
            "pin_mode_video_end_of_file",
            "pin_mode_video_shuffle",
            "pin_pause_audio",
            "pin_pause_video",
            "remember_audio_volume",
            "remember_video_volume",
            "video_loop",
            "video_subtitles",
            "video_volume",
        ],
    ),
    (
        "Performance",
        &[
            "animated_webp_budget_mb",
            "decode_budget_gb",
            "document_cache_mb",
            "general_disk_cache_mb",
            "image_cache_mb",
            "image_disk_cache_mb",
            "others_cache_mb",
            "respect_away_timer",
            "tick_ms",
            "video_hw_accel",
        ],
    ),
    (
        "Engine",
        &[
            "afk_timer_seconds",
            "deckcraft_path",
            "engine_give_up_seconds",
            "f3d_idle",
            "f3d_path",
            "ffmpeg_path",
            "gridcraft_path",
            "libreoffice_path",
            "mpv_path",
            "office_engine",
            "office_engine_idle",
            "office_fallback",
            "onlyoffice_path",
            "video_engine",
            "video_engine_fallback",
            "video_engine_idle",
            "webview_idle",
            "webview_pdf_idle",
            "wordcraft_path",
        ],
    ),
    (
        "Advanced",
        &[
            "audio_mark_offset_y",
            "config_version",
            "beat_hz",
            "hdr_exposure",
            "hdr_tone_map",
            "pin_zoom_bounce_gate",
            "pin_zoom_bounce_ms",
            "pin_zoom_bounce_power",
            "pin_zoom_bounce_speed_ms",
            "spinner_delay_ms",
            "text_scroll_far_edge_grace_pixels",
            "ttc_face",
            "webp_playback_fps",
            "animated_fps_max",
            "min_reader",
        ],
    ),
    // `Custom Preview` submenu keys. `custom_preset_order` is top-first (first preset claiming
    // an extension wins) and stays a `[settings]` key because `[custom:*]` sections live in a map
    // (alphabetical, source order lost); `custom_presets::read_all` sorts presets by it. It maps
    // to no `AppConfig` field; `src/config/config/ini_mapping.rs::KEYS_NOTHING_READS` lists it.
    (
        "Custom Preview",
        &["custom_preset_order", "custom_preview_enabled"],
    ),
    // `excluded_extensions`: one global deny list. INVARIANT: outranks every kind list, every
    // custom preset and file content (`AppConfig::excludes`, `src/formats/routing.rs::named_as`,
    // `src/config/config/custom_presets.rs::preset_for`). Hand-edited only (no tray row); own
    // heading below the menus marks it as the global override.
    ("Exclusions", &["excluded_extensions"]),
];

/// Append `key=value\n` (or `key\n` when the value is `None`) for each entry.
fn write_keys(out: &mut String, keys: &[(&str, &Option<String>)]) {
    for (key, value) in keys {
        out.push_str(key);
        if let Some(value) = value {
            out.push('=');
            out.push_str(value);
        }
        out.push('\n');
    }
}

/// Render `ini` as deterministic `config.ini` text: `[settings]` first with keys grouped under
/// `; <heading>` per `SETTING_GROUPS` (each group sorted by key, unlisted keys last under
/// `; Ungrouped`), then every other section sorted by name with its keys sorted.
///
/// WHY: `configparser::ini::Ini` stores sections and keys in hash maps, so its own writer emits
/// a different order every call and would reshuffle a hand-edited file; this order never moves.
/// Output is `[section]` / `key=value` lines plus `;` comment headings (not parsed back), blank
/// line between sections and none before the first heading.
pub(super) fn ordered_text(ini: &Ini) -> String {
    let map = ini.get_map_ref();

    let mut sections: Vec<&str> = map.keys().map(String::as_str).collect();
    // `[settings]` first (`false` key only for it), then the rest by section name.
    sections.sort_unstable_by_key(|section| (*section != CONFIG_SECTION, *section));

    let mut out = String::new();
    for section in sections {
        let Some(keys) = map.get(section) else {
            continue;
        };

        // Blank line between sections; none above the first. Without it a list section directly
        // under the last heading reads as part of that group.
        if !out.is_empty() {
            out.push('\n');
        }

        out.push('[');
        out.push_str(section);
        out.push_str("]\n");

        let mut keys: Vec<(&str, &Option<String>)> = keys
            .iter()
            .map(|(key, value)| (key.as_str(), value))
            .collect();

        // Non-settings sections: no headings, keys sorted alphabetically (`[text]` holds
        // `extensions` and `names`).
        if section != CONFIG_SECTION {
            keys.sort_unstable_by_key(|(key, _)| *key);
            write_keys(&mut out, &keys);
            continue;
        }

        let mut written: Vec<&str> = Vec::new();
        for (heading, heading_keys) in SETTING_GROUPS {
            let mut in_heading: Vec<(&str, &Option<String>)> = keys
                .iter()
                .copied()
                .filter(|(key, _)| heading_keys.contains(key))
                .collect();
            if in_heading.is_empty() {
                continue;
            }
            in_heading.sort_unstable_by_key(|(key, _)| *key);

            // No blank line above the first heading (nothing above it but `[settings]`).
            if !written.is_empty() {
                out.push('\n');
            }
            out.push_str("; ");
            out.push_str(heading);
            out.push('\n');
            write_keys(&mut out, &in_heading);
            written.extend(in_heading.iter().map(|(key, _)| *key));
        }

        let mut ungrouped: Vec<(&str, &Option<String>)> = keys
            .into_iter()
            .filter(|(key, _)| !written.contains(key))
            .collect();
        if !ungrouped.is_empty() {
            ungrouped.sort_unstable_by_key(|(key, _)| *key);
            out.push_str("\n; Ungrouped\n");
            write_keys(&mut out, &ungrouped);
        }
    }

    out
}

/// Whether the known `; <heading>` lines in `config.ini` text are missing, repeated or in an
/// order other than `SETTING_GROUPS` (the order this build writes).
///
/// Headings are comments only: settings read identically under any grouping; only a rewrite
/// (`save` -> `ordered_text`) restores this build's grouping, so an old grouping is rewritten
/// once and is clean on the next read.
/// WHY text rather than the parsed `Ini`: a parse drops comments, and the watcher reloads on
/// file changes — a file the app just wrote must not look like one to write again.
/// XREF: `load` (calls this and forces `save` when true), `ordered_text`.
pub(super) fn headings_are_old(text: &str) -> bool {
    // Known headings in file order, matched on the trimmed full line (`; ` prefix, exact
    // remainder) so a key/value spelling a heading is not counted, and trailing whitespace or
    // CRLF is ignored.
    let listed: Vec<&str> = text
        .lines()
        .filter_map(|line| {
            SETTING_GROUPS
                .iter()
                .map(|(heading, _)| *heading)
                .find(|heading| line.trim_end().strip_prefix("; ") == Some(*heading))
        })
        .collect();

    // Expected order = SETTING_GROUPS order. Unknown headings (`; Ungrouped`, others) are
    // ignored; a missing, extra-known or reordered heading makes `listed != written`.
    let written: Vec<&str> = SETTING_GROUPS.iter().map(|(heading, _)| *heading).collect();

    listed != written
}

/// Parse `text` as this app's `config.ini`; `None` when it is not one: `Ini::read` error, no
/// `[settings]` section, or an empty `[settings]` (zero-length/truncated write, or foreign INI).
///
/// CONTRACT: `None` means "not a config of this app", not "empty config" — callers must not
/// write defaults over such a file (`load`, `reload_from_disk`). Reading nothing out of one
/// would leave defaults in memory whose absent keys `differs` would then report as a write.
pub(super) fn read_ini(text: &str) -> Option<Ini> {
    let mut ini = Ini::new();
    if ini.read(text.to_string()).is_err() {
        return None;
    }

    ini.get_map_ref()
        .get(CONFIG_SECTION)
        .is_some_and(|settings| !settings.is_empty())
        .then_some(ini)
}

/// Read and delete the reset markers beside `config.ini`, returning
/// `(reset_settings, reset_extensions)` for `load` to apply.
///
/// CONTRACT: each marker present is removed here (`fs::remove_file`, errors ignored) before the
/// reset runs, so it applies once even if the following save fails.
/// GOTCHA: `packaging/nsis/installer.nsi` no longer writes these markers (its reset page was
/// dropped and it writes nothing beside `config.ini`); only tests create them today, but `load`
/// still honours externally created ones.
pub(super) fn take_reset_markers(folder: &Path) -> (bool, bool) {
    let settings = folder.join("reset-settings.marker");
    let extensions = folder.join("reset-extensions.marker");

    let reset_settings = settings.exists();
    let reset_extensions = extensions.exists();

    if reset_settings {
        let _ = fs::remove_file(&settings);
    }
    if reset_extensions {
        let _ = fs::remove_file(&extensions);
    }

    (reset_settings, reset_extensions)
}

/// Serializes `ConfigFolderOfItsOwn` guards: one guarded test at a time holds the app config
/// path. Test builds never touch the machine's real `config.ini`, which a running app's watcher
/// reloads (`src/main.rs::watch_the_configuration`) and would write back into its own state.
#[cfg(test)]
static FILE_TURN: std::sync::Mutex<()> = std::sync::Mutex::new(());

#[cfg(test)]
static HELD_FOLDER: std::sync::Mutex<Option<(std::thread::ThreadId, PathBuf)>> =
    std::sync::Mutex::new(None);

/// Test guard holding a temp config folder (`config.ini` inside) for its owner thread; `Drop`
/// clears `HELD_FOLDER` and removes the folder and everything the app wrote in it.
///
/// INVARIANT: `test_folder` returns this folder only to the thread that took the guard; any
/// other test thread gets the per-process fallback folder, so an unguarded save cannot land in
/// the middle of this test's save/read-back round trip (see `test_folder`).
/// XREF: `ConfigFolderOfItsOwn::take`, `test_folder`, `AppConfig::folder`.
#[cfg(test)]
pub(crate) struct ConfigFolderOfItsOwn {
    path: PathBuf,
    _turn: std::sync::MutexGuard<'static, ()>,
}

#[cfg(test)]
impl ConfigFolderOfItsOwn {
    /// Lock `FILE_TURN`, create `rust-hover-preview-config-<pid>-<n>` in the temp dir, publish
    /// `(current thread, folder)` in `HELD_FOLDER`, and return the guard owning the turn.
    /// Poisoned `FILE_TURN` is recovered (`into_inner`) so one panicked test does not break later
    /// ones.
    pub(crate) fn take() -> Self {
        // ORDER: take `FILE_TURN` before publishing `HELD_FOLDER`; `Drop` clears `HELD_FOLDER`
        // before the guard (field drop order) releases the turn.
        let _turn = FILE_TURN
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());

        static NEXT: std::sync::atomic::AtomicU32 = std::sync::atomic::AtomicU32::new(0);
        let path = std::env::temp_dir().join(format!(
            "rust-hover-preview-config-{}-{}",
            std::process::id(),
            NEXT.fetch_add(1, std::sync::atomic::Ordering::Relaxed)
        ));
        let _ = fs::create_dir_all(&path);

        *HELD_FOLDER
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner()) =
            Some((std::thread::current().id(), path.clone()));

        Self { path, _turn }
    }

    /// Path of `config.ini` inside this guard's folder.
    pub(crate) fn config_file(&self) -> PathBuf {
        self.path.join("config.ini")
    }
}

#[cfg(test)]
impl Drop for ConfigFolderOfItsOwn {
    fn drop(&mut self) {
        let mut held = HELD_FOLDER
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        *held = None;
        let _ = fs::remove_dir_all(&self.path);
    }
}

/// Put engine choices naming missing programs back to installed ones; runs on `load` and on
/// every `reload_from_disk`.
///
/// CONTRACT: `video_engine` not `installed_in(config)` -> `DEFAULT_VIDEO_ENGINE` (`Best`); Office
/// engines are handled by `src/formats/office_formats.rs::reset_unavailable_choices`.
/// ORDER: `src/formats/codecs.rs::refresh` first — clears the between-hover probe caches (ffplay,
/// ffprobe, mpv, normalize, f3d); a machine that lost mpv mid-run is otherwise answered from
/// cache. Reloads happen at start, tray menu open and config file changes, never per hover.
/// INVARIANT: never locks `CONFIG` (a reload already holds it); probes use the passed
/// `&AppConfig` (`installed_in`) and each codec cache's own lock.
fn reset_engine_choices(config: &mut AppConfig) {
    crate::formats::codecs::refresh();

    if !config.video_engine.installed_in(config) {
        config.video_engine = DEFAULT_VIDEO_ENGINE;
    }

    crate::formats::office_formats::reset_unavailable_choices(config);
}

/// Config folder for test builds: the guarded folder of `HELD_FOLDER` when the current thread
/// owns it, else the per-process temp folder `rust-hover-preview-tests-<pid>`. Never the
/// machine's real config folder.
///
/// WHY thread-scoped: a test beside a guarded one (tray menu, chrome button, its own save) asks
/// from its own thread; handing it the guarded folder would inject writes into that test's
/// save/read-back round trip (`HELD_FOLDER`).
#[cfg(test)]
fn test_folder() -> PathBuf {
    let held = HELD_FOLDER
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());

    match held.as_ref() {
        Some((thread, path)) if *thread == std::thread::current().id() => path.clone(),
        // Per-process folder, not a shared name across runs: leftovers from a failed run were
        // read back as the next run's own
        // (`src/ui/preview_window/event_loop.rs::config_reload_tests`,
        // `src/ui/preview_window/tests/dropped_files.rs`).
        _ => std::env::temp_dir().join(format!("rust-hover-preview-tests-{}", std::process::id())),
    }
}

impl AppConfig {
    /// The app's config folder: `%APPDATA%\rust-hover-preview` normally, the portable data
    /// root (`crate::paths::data_root`, `.portable` beside the exe) when set, or `None` with no
    /// profile dir. Holds `config.ini`, `theme/` and `lang/`.
    /// `#[cfg(test)]`: always `test_folder()` — never the machine's file the running app watches
    /// (`ConfigFolderOfItsOwn`).
    fn folder() -> Option<PathBuf> {
        #[cfg(test)]
        {
            Some(test_folder())
        }

        #[cfg(not(test))]
        {
            if let Some(portable) = crate::paths::data_root() {
                return Some(portable.to_path_buf());
            }
            BaseDirs::new().map(|dirs| dirs.config_dir().join("rust-hover-preview"))
        }
    }

    pub fn config_path() -> Option<PathBuf> {
        Self::folder().map(|folder| folder.join("config.ini"))
    }

    /// User `.tmTheme` folder: `<config folder>/theme`.
    pub fn theme_dir() -> Option<PathBuf> {
        Self::folder().map(|folder| folder.join("theme"))
    }

    /// User language folder: `<config folder>/lang`. Folder layer of `src/lang/mod.rs`: a file
    /// for a baked locale overrides it per key (folder wins); a locale with no baked file is a
    /// language of its own.
    pub fn lang_dir() -> Option<PathBuf> {
        Self::folder().map(|folder| folder.join("lang"))
    }

    /// Load the configuration, repairing what the file has wrong or missing.
    ///
    /// Fresh run (`config.ini` absent -> `is_first_run = true`): `Default` is saved at the end.
    /// Existing file: `read_ini` parses; `headings_are_old` flags old heading grouping;
    /// `migrate::apply_pending` runs version steps (or on `Ahead::NewerThanThisBuild` prints to
    /// stderr and sets `ahead_of_us = Stated::is_ahead_of_this_build`); `lists::repair_older_lists`
    /// brings app-authored old built-in lists to current; `apply_ini` reads settings;
    /// `repair_stranded_pin_gate` and `reset_engine_choices` run; then `save()` runs only when
    /// `!ahead_of_us && (repaired || differs)`.
    /// CONTRACT: a file this build wrote and nobody touched is left byte-identical (no rewrite
    /// loop for the watcher). A rewritten file is regenerated from `to_ini` via `ordered_text`
    /// (comments and key order are not preserved).
    /// ORDER: reset markers beside the file are consumed after the load and saved before return
    /// (`take_reset_markers`).
    pub fn load() -> Self {
        let mut config = Self::default();

        // Create `theme/` before anything lists it, so adding a theme is dropping a file into a
        // path the app can name.
        theme_files::ensure();
        // Same for `lang/`: a translation is dropped into a folder the app already created.
        crate::lang::ensure_folder();

        let Some(path) = Self::config_path() else {
            return config;
        };

        config.is_first_run = !path.exists();
        if !config.is_first_run {
            // Unreadable file: leave it untouched — defaults are never written over a file this
            // app cannot read. GOTCHA: `is_first_run` was latched from `path.exists()` above; a
            // file deleted between that check and this read keeps `is_first_run == false`, so the
            // fresh-install `save` below does not run for it.
            //
            // Read via `fs::read_to_string` + `read_ini` instead of `Ini::load`: a parse drops
            // comments, and `headings_are_old` must see the raw text. A file with no non-empty
            // `[settings]` (zero-length included) is skipped (`read_ini`).
            if let Ok(text) = fs::read_to_string(&path) {
                if let Some(mut ini) = read_ini(&text) {
                    let old_headings = headings_are_old(&text);

                    // Version stamps first: `apply_pending` runs `STEPS` selected from
                    // `stated.version`. GOTCHA: `whole_file` (`config_version <
                    // MIN_SUPPORTED_VERSION`) only stamps both numbers and marks the file
                    // touched; settings are still read from the file by `apply_ini`, not replaced
                    // with recommended defaults (`src/config/config/migrate.rs::Applied`).
                    let stated = migrate::Stated::of(&ini);
                    let mut repaired = old_headings;
                    let mut ahead_of_us = false;

                    match migrate::apply_pending(&mut ini, stated) {
                        Ok(bumped) => {
                            // Print the steps' `why` so a setting that moves between starts is
                            // explained (`Applied::says_itself`).
                            // GOTCHA: `||` short-circuits — when the migration touched anything,
                            // `lists::repair_older_lists` is skipped on this load; the save below
                            // rewrites the file and the next load repairs the lists.
                            if let Some(says) = bumped.says_itself() {
                                eprintln!("config.ini: {says}");
                            }
                            repaired |=
                                bumped.touched_anything() || lists::repair_older_lists(&mut ini);
                        }
                        Err(ahead) => {
                            // `Ahead::NewerThanThisBuild`: no steps, no list repair. The file is
                            // still read — its settings are used as written for this process's
                            // lifetime; defaults would silently revert every setting.
                            // `ahead_of_us = stated.is_ahead_of_this_build()` (`min_reader >
                            // SELF_MIN_READER`) suppresses the rewrite below; `save` re-checks the
                            // same predicate via `file_is_ahead_of_us`.
                            eprintln!("config.ini: {}", ahead.says_itself());
                            ahead_of_us = stated.is_ahead_of_this_build();
                        }
                    }

                    config.apply_ini(&ini);

                    // Stranded pin gate (`Both` + `HoverOnly` + `pin_enabled == false`): no tray
                    // row or toggle press can re-enable pinning. Restored before `differs`, so the
                    // save below writes the corrected value back.
                    config.repair_stranded_pin_gate();

                    // Engine choice naming a missing program -> installed one
                    // (`reset_engine_choices`; the tray row is greyed on `installed_in`).
                    reset_engine_choices(&mut config);

                    // Rewrite when a repair flagged the file (old headings, migrated stamps/keys,
                    // repaired lists) or `differs` is true: a missing key, a value that is not
                    // the canonical spelling `to_ini` writes (unreadable values keep the default,
                    // so they differ), or any extra key (e.g. a retired name). `ahead_of_us`
                    // suppresses this; `save` also refuses a newer-build file itself.
                    if !ahead_of_us && (repaired || config.differs(&ini)) {
                        config.save();
                    }
                }
            }
        }

        if config.is_first_run {
            config.save();
        }

        // Reset markers beside `config.ini`: read after the file itself and before `config` is
        // returned, so the reset is what the caller gets. `take_reset_markers` deletes them, so
        // the reset applies once. GOTCHA: the NSIS installer no longer writes them (no reset page).
        if let Some(folder) = Self::folder() {
            let (reset_settings, reset_extensions) = take_reset_markers(&folder);

            if reset_settings || reset_extensions {
                if reset_settings {
                    config.reset_to_recommended();
                }
                if reset_extensions {
                    config.reset_extension_lists();
                }

                config.save();
            }
        }

        config
    }

    /// Re-read `config.ini` after a file change, applying the same repairs as `load` in memory
    /// only — never writes the file.
    ///
    /// Applied: `migrate::apply_pending` (stamps/steps in `ini`), `lists::repair_older_lists`
    /// when not ahead, `apply_ini` (with legacy key aliases), `repair_stranded_pin_gate`,
    /// `reset_engine_choices`. What the file has wrong or missing is fixed in the held
    /// `AppConfig`; the file keeps its current text until a later `save` rewrites it.
    /// WHY no write: the file may be open in the user's editor (`Edit Config.ini`); an in-place
    /// editor write can be read half-written, and writing back would overwrite the user's edit. A
    /// write here would also echo an external write back as the app's own (see `save`).
    pub fn reload_from_disk(&mut self) {
        if let Some(path) = Self::config_path() {
            if let Ok(text) = fs::read_to_string(&path) {
                if let Some(mut ini) = read_ini(&text) {
                    // Version stamps first, as in `load`: steps are applied to `ini`; on
                    // `Ahead::NewerThanThisBuild` no step or repair runs, and
                    // `stated.is_ahead_of_this_build()` gates the list repair below. The file's
                    // settings are still read by `apply_ini` (used as written).
                    let stated = migrate::Stated::of(&ini);
                    let ahead_of_us = match migrate::apply_pending(&mut ini, stated) {
                        Ok(_) => false,
                        Err(ahead) => {
                            // Same stderr message as `load`; `ahead_of_us` becomes
                            // `stated.is_ahead_of_this_build()`, which skips list repair below
                            // (this function never writes).
                            eprintln!("config.ini: {}", ahead.says_itself());
                            stated.is_ahead_of_this_build()
                        }
                    };

                    // Repairs are read into the config, not written back: older built-in lists
                    // (when not ahead) and legacy key aliases (`apply_ini`) take effect from here
                    // on; the file keeps its text until a later `save`. Heading grouping needs no
                    // repair on read — only `load` checks `headings_are_old`.
                    if !ahead_of_us {
                        lists::repair_older_lists(&mut ini);
                    }
                    self.apply_ini(&ini);

                    // Stranded pin gate repaired in memory only; `reload_from_disk` never writes.
                    self.repair_stranded_pin_gate();

                    // Engine repair for the same reason: choice naming a missing program is
                    // replaced with an installed one (`reset_engine_choices`).
                    reset_engine_choices(self);
                }
            }
        }
    }

    /// `reload_from_disk`, but keep the held `(video, audio)` level where the file still holds
    /// the value this process last saved (`last_written_levels`), and return
    /// `(video_changed, audio_changed)` relative to the values held before the reload.
    ///
    /// WHY: the watcher reloads after this process's own save, when the file can hold a level
    /// older than the knob; a half equal to the last written value is restored to the in-hand
    /// value and reports `false` (no publisher pushes the stale file level). A half at any other
    /// value is a hand edit and is taken whole.
    pub fn reload_from_disk_keeping_our_own_levels(&mut self) -> (bool, bool) {
        let before = (self.video_volume, self.audio_volume);
        self.reload_from_disk();

        if let Some((video, audio)) = last_written_levels() {
            if self.video_volume == video && self.video_volume != before.0 {
                self.video_volume = before.0;
            }
            if self.audio_volume == audio && self.audio_volume != before.1 {
                self.audio_volume = before.1;
            }
        }

        (self.video_volume != before.0, self.audio_volume != before.1)
    }

    /// Write `config.ini` as `ordered_text(&self.to_ini())`: staged beside it as `config.ini.new`
    /// (`write_all` + `sync_all`) then `fs::rename`d over it, so an interrupted write leaves the
    /// old file whole rather than zero-length (an empty file is not a config, see `read_ini`).
    ///
    /// CONTRACT: no-op when `file_is_ahead_of_us()` (on-disk file written by a newer build) —
    /// enforced at this single write door for every caller (tray row, reset, first run, start).
    /// CONTRACT: on rename failure (existing file opened without delete share, e.g. an editor),
    /// the staged file is removed and the text is written in place (`fs::write`).
    /// `LAST_WRITTEN_LEVELS` is updated whenever the staged write succeeded (rename/fallback
    /// result unchecked).
    /// WHY staged: `scripts/build-release.ps1` force-kills a running copy before linking over the
    /// exe; `sync_all` also guards power loss between write and rename.
    pub fn save(&self) {
        // Single write door: refuse to overwrite a file a newer build wrote (that build may name
        // keys this one cannot, and a write would silently drop them). The predicate re-reads the
        // file each call (`file_is_ahead_of_us`), never a cached flag.
        if file_is_ahead_of_us() {
            return;
        }

        if let Some(path) = Self::config_path() {
            if let Some(parent) = path.parent() {
                let _ = fs::create_dir_all(parent);
            }

            let text = ordered_text(&self.to_ini());
            let staged = path.with_extension("ini.new");
            // `sync_all` flushes the staged file to disk before the rename: otherwise power loss
            // between write and rename could leave a zero-length `config.ini` under the app name.
            let staged_written = fs::OpenOptions::new()
                .write(true)
                .create(true)
                .truncate(true)
                .open(&staged)
                .and_then(|mut file| {
                    file.write_all(text.as_bytes())
                        .and_then(|()| file.sync_all())
                });

            if staged_written.is_ok() {
                // Atomic replace: readers see either the old whole file or the new whole text.
                if fs::rename(&staged, &path).is_err() {
                    // Rename refused (existing file shared without delete access, e.g. an open
                    // editor): drop the staged file and write in place so the setting is not lost
                    // to the next read.
                    let _ = fs::remove_file(&staged);
                    let _ = fs::write(&path, text);
                }

                // Record the clamped levels this write put on disk (video, audio) so a watcher
                // reload of our own save does not take them back
                // (`reload_from_disk_keeping_our_own_levels`).
                *LAST_WRITTEN_LEVELS
                    .lock()
                    .unwrap_or_else(|poisoned| poisoned.into_inner()) = Some((
                    sanitize_volume(self.video_volume),
                    sanitize_volume(self.audio_volume),
                ));
            } else {
                let _ = fs::remove_file(&staged);
            }
        }
    }

    /// Reset every persisted setting to `Default` (this build's recommended values), keeping
    /// extension lists, `custom_presets`, `excluded_extensions`, `is_first_run` and
    /// `run_as_administrator` as they are.
    ///
    /// Written as values rather than by removing `config.ini` (an absent file is a first run).
    /// `is_first_run` is runtime-only, carried so a reset during a first run stays one.
    /// WHY `run_as_administrator` is kept: its off state removes the elevated scheduled task, a
    /// machine write needing the elevated token — resetting it would raise a UAC prompt mid-dialog
    /// (or fail silently if refused); keeping it leaves file and machine in agreement.
    /// WHY presets/exclusions/lists are kept: user-authored data, not app defaults; lists are reset
    /// by `reset_extension_lists` instead.
    pub fn reset_to_recommended(&mut self) {
        let taken = lists::held(self);
        let presets = self.custom_presets.clone();
        let excluded_extensions = self.excluded_extensions.clone();
        let is_first_run = self.is_first_run;
        let run_as_administrator = self.run_as_administrator;

        *self = Self::default();
        self.is_first_run = is_first_run;
        self.run_as_administrator = run_as_administrator;
        lists::put(self, taken);
        self.custom_presets = presets;
        self.excluded_extensions = excluded_extensions;
    }

    /// Reset every `LIST` row's extension list to its built-in list (`lists::reset_built_in`);
    /// no other setting or preset is touched.
    pub fn reset_extension_lists(&mut self) {
        lists::reset_built_in(self);
    }

    /// Settings whose `to_ini` value differs from `Default::to_ini()`, sorted by key, as
    /// `(key, now, recommended)`.
    ///
    /// CONTRACT: `[settings]` keys only (lists and `[custom:*]` presets live in other sections);
    /// `now`/`recommended` are the file spellings (`to_ini` strings; `now` is empty when the key
    /// is absent). `run_as_administrator` and `excluded_extensions` are filtered out because
    /// `reset_to_recommended` keeps them; the result drives whether the tray reset row is enabled
    /// and the dialog's list.
    pub fn settings_apart_from_recommended(&self) -> Vec<(String, String, String)> {
        let recommended = Self::default().to_ini();
        let mine = self.to_ini();
        let mut apart = Vec::new();

        let Some(keys) = recommended.get_map_ref().get(CONFIG_SECTION) else {
            return apart;
        };

        for (key, wanted) in keys {
            let now = mine.get(CONFIG_SECTION, key);

            if now != *wanted {
                apart.push((
                    key.clone(),
                    now.unwrap_or_default(),
                    wanted.clone().unwrap_or_default(),
                ));
            }
        }

        apart.sort();
        // Keys a reset leaves alone are not offered as changes (`reset_to_recommended`).
        apart.retain(|(key, ..)| key != "run_as_administrator" && key != "excluded_extensions");
        apart
    }

    /// Non-`[settings]` sections whose keys differ from `Default::to_ini()`, sorted.
    ///
    /// CONTRACT: one name per section even when the section holds two lists (`text` =
    /// `extensions` + `names`). GOTCHA: `to_ini` also emits `[custom:<name>]` preset sections, so
    /// those names are returned too although `reset_extension_lists` only resets `LIST` rows.
    pub fn lists_apart_from_built_in(&self) -> Vec<String> {
        let built_in = Self::default().to_ini();
        let mine = self.to_ini();
        let mut apart = Vec::new();

        for (section, keys) in mine.get_map_ref() {
            if section == CONFIG_SECTION {
                continue;
            }

            if keys
                .keys()
                .any(|key| mine.get(section, key) != built_in.get(section, key))
            {
                apart.push(section.clone());
            }
        }

        apart.sort();
        apart
    }
}
