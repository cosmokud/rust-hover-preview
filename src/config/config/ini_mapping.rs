//! `config.ini` field mapping: `AppConfig::to_ini` (write shape), `AppConfig::differs`
//! (file-vs-app comparison), `AppConfig::apply_ini` (read into config).
//! Lists go through `src/formats/lists/list_store.rs`; `[custom:<name>]` presets through
//! `src/config/config/custom_presets.rs`. A new persisted field needs `to_ini` + `apply_ini`
//! wiring (and a `SETTING_GROUPS` row in `src/config/config/settings_io.rs`); `differs`
//! derives from `to_ini`.

use configparser::ini::Ini;

use crate::formats::lists;
use crate::readers::tone_map::Curve;

use super::app_config::AppConfig;
use super::defaults::{
    parse_text_font_scale, sanitize_animated_fps_max, sanitize_animated_webp_budget_mb,
    sanitize_audio_mark_offset_y, sanitize_decode_budget_gb, sanitize_document_cache_mb,
    sanitize_engine_give_up_secs, sanitize_general_disk_cache_mb, sanitize_hdr_exposure,
    sanitize_image_cache_mb, sanitize_image_disk_cache_mb, sanitize_language,
    sanitize_others_cache_mb, sanitize_pin_zoom_bounce_ms, sanitize_pin_zoom_bounce_power,
    sanitize_pin_zoom_bounce_speed_ms, sanitize_program_path, sanitize_spinner_delay_ms,
    sanitize_text_font_scale_percent, sanitize_text_scroll_far_edge_grace_pixels, sanitize_tick_ms,
    sanitize_ttc_face, sanitize_update_check_hours, sanitize_volume, sanitize_webp_playback_fps,
    CONFIG_SECTION,
};
use super::migrate;
use super::setting_types::{
    sanitize_afk_timer_secs, sanitize_dds_background, sanitize_hover_chrome_transparency,
    sanitize_html_background, sanitize_zoom_background, AudioSeek, AvoidMode, BeatHz, EngineIdle,
    HoverChromeBar, HoverInfoMode, InfoPanelMode, InfoPanelPosition, MarkdownMode, OfficeEngine,
    OfficeFallback, PinEndOfFile, PinInfoMode, PinMinimizeTo, PinNavFileTypes, PinOutOfFocus,
    PinScalingMode, PinShortcutsMode, PreviewMode, PreviewScale, TextTheme, ToggleKeyTarget,
    TransparentBackground, TriggerKeyMode, VideoEngine,
};

impl AppConfig {
    /// The settings as `config.ini` holds them: every key this build writes plus its written
    /// value.
    /// CONTRACT: the single source for `AppConfig::save` (via `ordered_text`) and
    /// `AppConfig::differs`. A written key not read back by `apply_ini` fails
    /// `src/config/config/tests/persistence.rs::every_key_the_file_writes_is_a_key_the_file_reads`
    /// unless listed in `KEYS_NOTHING_READS`.
    /// XREF: src/config/config/settings_io.rs::AppConfig::save.
    pub(super) fn to_ini(&self) -> Ini {
        let mut ini = Ini::new();
        // File-shape stamps under `[settings]` (grouped under `Advanced` by `ordered_text`):
        // `config_version` = `migrate::CURRENT_VERSION`, `min_reader` = `migrate::SELF_MIN_READER`
        // (`src/config/config/migrate.rs`). A file whose `min_reader` exceeds this build's
        // `SELF_MIN_READER` is read but never written (`Stated::is_ahead_of_this_build`,
        // `src/config/config/settings_io.rs::file_is_ahead_of_us`).
        //
        // Neither maps to an `AppConfig` field and `apply_ini` never reads them; both are in
        // `KEYS_NOTHING_READS` so the test
        // `src/config/config/tests/persistence.rs::every_key_the_file_writes_is_a_key_the_file_reads`
        // skips them.
        ini.set(
            CONFIG_SECTION,
            migrate::CURRENT_VERSION_KEY,
            Some(migrate::CURRENT_VERSION.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            migrate::MIN_READER_KEY,
            Some(migrate::SELF_MIN_READER.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "run_at_startup",
            Some(self.run_at_startup.to_string()),
        );
        // Elevated start: `run_as_administrator` (logon task raises this app as admin) and
        // `elevate_hand_offs` (an elevated run hands its admin token to programs it starts).
        // Both default false (`DEFAULT_RUN_AS_ADMINISTRATOR`, `DEFAULT_ELEVATE_HAND_OFFS`);
        // absent keys keep the fresh default false, then `differs` writes them back.
        ini.set(
            CONFIG_SECTION,
            "run_as_administrator",
            Some(self.run_as_administrator.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "elevate_hand_offs",
            Some(self.elevate_hand_offs.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "check_for_updates",
            Some(self.check_for_updates.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "silent_auto_update",
            Some(self.silent_auto_update.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "update_check_hours",
            Some(self.update_check_hours.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hover_delay_ms",
            Some(self.hover_delay_ms.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "preview_enabled",
            Some(self.preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "preview_mode",
            Some(self.preview_mode.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "browse_dialog_preview_enabled",
            Some(self.browse_dialog_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "everything_previews",
            Some(self.everything_previews.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "q_dir_previews",
            Some(self.q_dir_previews.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "rustyfiles_previews",
            Some(self.rustyfiles_previews.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "arke_previews",
            Some(self.arke_previews.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "gpui_app_previews",
            Some(self.gpui_app_previews.to_string()),
        );
        ini.set(CONFIG_SECTION, "toggle_key", Some(self.toggle_key.clone()));
        ini.set(
            CONFIG_SECTION,
            "toggle_key_target",
            Some(self.toggle_key_target.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "trigger_key",
            Some(self.trigger_key.clone()),
        );
        ini.set(
            CONFIG_SECTION,
            "trigger_key_mode",
            Some(self.trigger_key_mode.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "trigger_key_enabled",
            Some(self.trigger_key_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "trigger_key_affect_pin_mode",
            Some(self.trigger_key_affect_pin_mode.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_enabled",
            Some(self.pin_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_always_on_top",
            Some(self.pin_always_on_top.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_always_on_top_affect_detached_window",
            Some(self.pin_always_on_top_affect_detached_window.to_string()),
        );
        ini.set(CONFIG_SECTION, "pin_key", Some(self.pin_key.clone()));
        ini.set(
            CONFIG_SECTION,
            "pin_minimize_to",
            Some(self.pin_minimize_to.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_info_mode",
            Some(self.pin_info_mode.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hover_info_mode",
            Some(self.hover_info_mode.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hover_chrome_bar",
            Some(self.hover_chrome_bar.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hover_info_panel_position",
            Some(self.hover_info_panel_position.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hover_info_panel_horizontal",
            Some(self.hover_info_panel_horizontal.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hover_info_panel_vertical",
            Some(
                self.hover_info_panel_vertical
                    .for_vertical()
                    .as_str()
                    .to_string(),
            ),
        );
        ini.set(
            CONFIG_SECTION,
            "hover_info_panel_persist_in_pin_mode",
            Some(self.hover_info_panel_persist_in_pin_mode.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hover_chrome_transparency",
            Some(sanitize_hover_chrome_transparency(self.hover_chrome_transparency).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_out_of_focus",
            Some(self.pin_out_of_focus.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_out_of_focus_affect_always_on_top",
            Some(self.pin_out_of_focus_affect_always_on_top.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_scaling_mode",
            Some(self.pin_scaling_mode.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_double_click_center",
            Some(self.pin_double_click_center.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_double_click_reset_size",
            Some(self.pin_double_click_reset_size.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_pause_video",
            Some(self.pin_pause_video.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_pause_audio",
            Some(self.pin_pause_audio.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_update_enabled",
            Some(self.pin_update_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_update_on_hover",
            Some(self.pin_update_on_hover.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_update_move_to_top",
            Some(self.pin_update_move_to_top.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_nav_image",
            Some(self.pin_nav_image.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_nav_video",
            Some(self.pin_nav_video.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_nav_audio",
            Some(self.pin_nav_audio.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_nav_others",
            Some(self.pin_nav_others.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_ctrl_right_click_menu",
            Some(self.pin_ctrl_right_click_menu.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_shortcuts_mode",
            Some(self.pin_shortcuts_mode.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_shortcuts_global_mode",
            Some(self.pin_shortcuts_global_mode.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_shortcuts_explorer_only",
            Some(self.pin_shortcuts_explorer_only.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_shortcuts_global_mode_affect_always_on_top",
            Some(
                self.pin_shortcuts_global_mode_affect_always_on_top
                    .to_string(),
            ),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_shortcuts_prioritize",
            Some(self.pin_shortcuts_prioritize.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_open_key",
            Some(self.pin_open_key.clone()),
        );
        ini.set(
            CONFIG_SECTION,
            "follow_cursor",
            Some(self.follow_cursor.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "bypass_placement",
            Some(self.bypass_placement.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "avoid_mode",
            Some(self.avoid_mode.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "same_file_rehover_delay_ms",
            Some(self.same_file_rehover_delay_ms.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "settling_delay_ms",
            Some(self.settling_delay_ms.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "prioritize_keyboard",
            Some(self.prioritize_keyboard.to_string()),
        );
        ini.set(CONFIG_SECTION, "tick_ms", Some(self.tick_ms.to_string()));
        ini.set(
            CONFIG_SECTION,
            "spinner_delay_ms",
            Some(sanitize_spinner_delay_ms(self.spinner_delay_ms).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_zoom_bounce_ms",
            Some(sanitize_pin_zoom_bounce_ms(self.pin_zoom_bounce_ms).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_zoom_bounce_gate",
            Some(self.pin_zoom_bounce_gate.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_zoom_bounce_speed_ms",
            Some(sanitize_pin_zoom_bounce_speed_ms(self.pin_zoom_bounce_speed_ms).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_zoom_bounce_power",
            Some(sanitize_pin_zoom_bounce_power(self.pin_zoom_bounce_power).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "audio_mark_offset_y",
            Some(sanitize_audio_mark_offset_y(self.audio_mark_offset_y).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "webp_playback_fps",
            Some(sanitize_webp_playback_fps(self.webp_playback_fps).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "animated_fps_max",
            Some(sanitize_animated_fps_max(self.animated_fps_max).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "image_cache_mb",
            Some(sanitize_image_cache_mb(self.image_cache_mb).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "others_cache_mb",
            Some(sanitize_others_cache_mb(self.others_cache_mb).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "image_background",
            Some(self.image_background.as_str().to_string()),
        );
        for (key, value) in [
            ("metadata_exif", self.metadata_exif),
            ("metadata_iptc", self.metadata_iptc),
            ("metadata_xmp", self.metadata_xmp),
            ("metadata_c2pa", self.metadata_c2pa),
            ("metadata_icc", self.metadata_icc),
            ("metadata_maker_notes", self.metadata_maker_notes),
        ] {
            ini.set(CONFIG_SECTION, key, Some(value.to_string()));
        }
        ini.set(
            CONFIG_SECTION,
            "zoom_background",
            Some(self.zoom_background.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "font_background",
            Some(self.font_background.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "dds_background",
            Some(self.dds_background.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "design_background",
            Some(self.design_background.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "html_background",
            Some(self.html_background.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "vector_background",
            Some(self.vector_background.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_volume",
            Some(sanitize_volume(self.video_volume).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "audio_volume",
            Some(sanitize_volume(self.audio_volume).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "audio_seek",
            Some(self.audio_seek.as_str().to_string()),
        );
        ini.set(CONFIG_SECTION, "beat_hz", Some(self.beat_hz.as_str()));
        ini.set(
            CONFIG_SECTION,
            "pin_mode_audio_seek",
            Some(self.pin_mode_audio_seek.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_mode_audio_end_of_file",
            Some(self.pin_mode_audio_end_of_file.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_mode_audio_shuffle",
            Some(self.pin_mode_audio_shuffle.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_mode_audio_camera_follows",
            Some(self.pin_mode_audio_camera_follows.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_mode_audio_playlist_always_open",
            Some(self.pin_mode_audio_playlist_always_open.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_mode_video_end_of_file",
            Some(self.pin_mode_video_end_of_file.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_mode_video_shuffle",
            Some(self.pin_mode_video_shuffle.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pin_mode_image_shuffle",
            Some(self.pin_mode_image_shuffle.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_loop",
            Some(self.video_loop.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "audio_loop",
            Some(self.audio_loop.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "normalize_volume",
            Some(self.normalize_volume.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "normalize_video_volume",
            Some(self.normalize_video_volume.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "remember_audio_volume",
            Some(self.remember_audio_volume.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "remember_video_volume",
            Some(self.remember_video_volume.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "preview_scale",
            Some(self.preview_scale.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_scale",
            Some(self.video_scale.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "audio_scale",
            Some(self.audio_scale.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "animated_scale",
            Some(self.animated_scale.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "vector_scale",
            Some(self.vector_scale.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "ebook_scale",
            Some(self.ebook_scale.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "document_scale",
            Some(self.document_scale.as_str()),
        );
        ini.set(CONFIG_SECTION, "font_scale", Some(self.font_scale.as_str()));
        ini.set(CONFIG_SECTION, "text_scale", Some(self.text_scale.as_str()));
        ini.set(
            CONFIG_SECTION,
            "design_scale",
            Some(self.design_scale.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "model_scale",
            Some(self.model_scale.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "ttc_face",
            Some(sanitize_ttc_face(self.ttc_face).to_string()),
        );
        ini.set(CONFIG_SECTION, "theme", Some(self.theme.as_str()));
        ini.set(CONFIG_SECTION, "language", Some(self.language.clone()));
        ini.set(
            CONFIG_SECTION,
            "markdown_mode",
            Some(self.markdown_mode.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "render_html",
            Some(self.render_html.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "image_preview_enabled",
            Some(self.image_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_preview_enabled",
            Some(self.video_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "audio_preview_enabled",
            Some(self.audio_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "text_preview_enabled",
            Some(self.text_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "ebook_preview_enabled",
            Some(self.ebook_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "archive_preview_enabled",
            Some(self.archive_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "document_preview_enabled",
            Some(self.document_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "font_preview_enabled",
            Some(self.font_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "design_preview_enabled",
            Some(self.design_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "vector_preview_enabled",
            Some(self.vector_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "f3d_preview_enabled",
            Some(self.f3d_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "document_cache_mb",
            Some(sanitize_document_cache_mb(self.document_cache_mb).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "image_disk_cache_mb",
            Some(sanitize_image_disk_cache_mb(self.image_disk_cache_mb).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "general_disk_cache_mb",
            Some(sanitize_general_disk_cache_mb(self.general_disk_cache_mb).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "office_engine",
            Some(self.office_engine.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "office_fallback",
            Some(self.office_fallback.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_engine",
            Some(self.video_engine.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_engine_fallback",
            Some(self.video_engine_fallback.to_string()),
        );
        // All engine `*_path` keys below (mpv/ffmpeg/f3d/libreoffice/onlyoffice/wordcraft/
        // gridcraft/deckcraft): written as held, trimmed on read by `sanitize_program_path`;
        // empty = no pick, resolver falls back to the first detected install (`DEFAULT_MPV_PATH`).
        ini.set(CONFIG_SECTION, "mpv_path", Some(self.mpv_path.clone()));
        ini.set(
            CONFIG_SECTION,
            "ffmpeg_path",
            Some(self.ffmpeg_path.clone()),
        );
        ini.set(CONFIG_SECTION, "f3d_path", Some(self.f3d_path.clone()));
        ini.set(
            CONFIG_SECTION,
            "libreoffice_path",
            Some(self.libreoffice_path.clone()),
        );
        ini.set(
            CONFIG_SECTION,
            "onlyoffice_path",
            Some(self.onlyoffice_path.clone()),
        );
        ini.set(
            CONFIG_SECTION,
            "wordcraft_path",
            Some(self.wordcraft_path.clone()),
        );
        ini.set(
            CONFIG_SECTION,
            "gridcraft_path",
            Some(self.gridcraft_path.clone()),
        );
        ini.set(
            CONFIG_SECTION,
            "deckcraft_path",
            Some(self.deckcraft_path.clone()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_subtitles",
            Some(self.video_subtitles.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_engine_idle",
            Some(self.video_engine_idle.as_str()),
        );
        ini.set(CONFIG_SECTION, "f3d_idle", Some(self.f3d_idle.as_str()));
        ini.set(
            CONFIG_SECTION,
            "office_engine_idle",
            Some(self.office_engine_idle.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "webview_idle",
            Some(self.webview_idle.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "webview_pdf_idle",
            Some(self.webview_pdf_idle.as_str()),
        );
        ini.set(
            CONFIG_SECTION,
            "afk_timer_seconds",
            Some(sanitize_afk_timer_secs(self.afk_timer_seconds).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "engine_give_up_seconds",
            Some(sanitize_engine_give_up_secs(self.engine_give_up_seconds).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "decode_budget_gb",
            Some(sanitize_decode_budget_gb(self.decode_budget_gb).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "animated_webp_budget_mb",
            Some(sanitize_animated_webp_budget_mb(self.animated_webp_budget_mb).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "respect_away_timer",
            Some(self.respect_away_timer.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "video_hw_accel",
            Some(self.video_hw_accel.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hdr_tone_map",
            Some(self.hdr_tone_map.as_str().to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "hdr_exposure",
            Some(sanitize_hdr_exposure(self.hdr_exposure).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "text_font_scale",
            Some(sanitize_text_font_scale_percent(self.text_font_scale_percent).to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "text_scroll_far_edge_grace_pixels",
            Some(
                sanitize_text_scroll_far_edge_grace_pixels(self.text_scroll_far_edge_grace_pixels)
                    .to_string(),
            ),
        );
        ini.set(
            CONFIG_SECTION,
            "text_show_extensionless",
            Some(self.text_show_extensionless.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "text_dont_preview_secrets",
            Some(self.text_dont_preview_secrets.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pdf_autofocus",
            Some(self.pdf_autofocus.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "pdf_full_mode",
            Some(self.pdf_full_mode.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "solo_pin_mode",
            Some(self.solo_pin_mode.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "custom_preview_enabled",
            Some(self.custom_preview_enabled.to_string()),
        );
        ini.set(
            CONFIG_SECTION,
            "excluded_extensions",
            Some(
                lists::sanitize_archive_extension_list(&self.excluded_extensions.join(","))
                    .join(","),
            ),
        );
        // Extension lists: one row per list in `src/formats/lists/list_store.rs::LISTS`
        // (`formats::lists::write_all`). Custom previews: one `[custom:<name>]` section each
        // (`src/config/config/custom_presets.rs::write_all`).
        lists::write_all(self, &mut ini);
        super::custom_presets::write_all(self, &mut ini);
        ini
    }

    /// Whether `config.ini` holds something other than what this app would write for the
    /// settings it has just read (`true` -> rewrite the file).
    /// CONTRACT: compared both ways against `to_ini`: every written key must be present with
    /// the written value, and every key in the file must be a key `to_ini` writes. Missing
    /// keys, unreadable values, and values clamped/rejected by a sanitizer all yield `true`.
    /// Extra keys (user-added, retired names, other builds) yield `true`; the rewrite drops
    /// them. Comments, blank lines, key order and headings are not keys and are not compared —
    /// a comment survives on disk until the next `save` regenerates the text via `ordered_text`
    /// (`src/config/config/settings_io.rs`).
    pub(super) fn differs(&self, ini: &Ini) -> bool {
        let wanted = self.to_ini();

        for (section, keys) in wanted.get_map_ref() {
            for (key, value) in keys {
                if ini.get(section, key) != *value {
                    return true;
                }
            }
        }

        for (section, keys) in ini.get_map_ref() {
            for key in keys.keys() {
                if wanted.get(section, key).is_none() {
                    return true;
                }
            }
        }

        false
    }

    /// Read `config.ini` values into `self` under current key names, including legacy aliases
    /// and retired-key seeding (see `migrate`, `lists::read_all`, `custom_presets::read_all`).
    /// CONTRACT: scalar settings absent from the file keep the value already held (the default
    /// on a fresh `AppConfig`); exceptions: `lists::read_all` resets an absent list key to its
    /// built-in list, `custom_presets::read_all` replaces presets from `[custom:*]` sections,
    /// and `engine_idle_from_ini` plus `webview_pdf_idle` resolve absent idle keys to
    /// `Away`/`Indefinite`. Unparsable values are ignored. Whether the file needs rewriting is
    /// `differs`' answer, not this read's.
    pub(super) fn apply_ini(&mut self, ini: &Ini) {
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "run_at_startup") {
            self.run_at_startup = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "run_as_administrator") {
            self.run_as_administrator = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "elevate_hand_offs") {
            self.elevate_hand_offs = value;
        }
        // Check GitHub for updates at startup, tray-menu open and timer (`src/app/updates.rs`).
        // Missing key keeps held value (fresh default true, `DEFAULT_CHECK_FOR_UPDATES`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "check_for_updates") {
            self.check_for_updates = value;
        }
        // Install a found update without asking once idle (`src/app/updates.rs::the_app_is_idle`).
        // Missing key keeps held value (fresh default false, `DEFAULT_SILENT_AUTO_UPDATE`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "silent_auto_update") {
            self.silent_auto_update = value;
        }
        // Update-check period, UNIT: hours; `sanitize_update_check_hours` clamps 1..=168 and
        // maps `0` -> `1`. Missing/unparsable keeps held value (fresh default 6,
        // `DEFAULT_UPDATE_CHECK_HOURS`).
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "update_check_hours") {
            self.update_check_hours = sanitize_update_check_hours(value);
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "hover_delay_ms") {
            self.hover_delay_ms = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "preview_enabled") {
            self.preview_enabled = value;
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "preview_mode") {
            if let Some(mode) = PreviewMode::from_str(&value) {
                self.preview_mode = mode;
            }
        }
        // Preview in Common Item Dialogs (`Ctrl+O`/`Save As`/folder pick). Missing key keeps
        // held value (fresh default true, `DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "browse_dialog_preview_enabled")
        {
            self.browse_dialog_preview_enabled = value;
        }
        // Preview in voidtools Everything result windows. Missing key keeps held value (fresh
        // default true, `DEFAULT_EVERYTHING_PREVIEWS`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "everything_previews") {
            self.everything_previews = value;
        }
        // Preview in Q-Dir panes. Missing key keeps held value (fresh default true,
        // `DEFAULT_Q_DIR_PREVIEWS`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "q_dir_previews") {
            self.q_dir_previews = value;
        }
        // Preview in rustyfiles windows. Missing key keeps held value (fresh default true,
        // `DEFAULT_RUSTYFILES_PREVIEWS`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "rustyfiles_previews") {
            self.rustyfiles_previews = value;
        }
        // Preview in Arke windows. Missing key keeps held value (fresh default true,
        // `DEFAULT_ARKE_PREVIEWS`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "arke_previews") {
            self.arke_previews = value;
        }
        // Preview in other GPUI windows. Missing key keeps held value (fresh default false,
        // `DEFAULT_GPUI_APP_PREVIEWS`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "gpui_app_previews") {
            self.gpui_app_previews = value;
        }
        // Global preview on/off key name; trimmed, empty ignored. Unknown spellings are kept
        // for the key watcher (`src/shell/key_input.rs::key_to_vk`), not rejected here.
        if let Some(value) = ini.get(CONFIG_SECTION, "toggle_key") {
            let value = value.trim();
            if !value.is_empty() {
                self.toggle_key = value.to_string();
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "toggle_key_target") {
            if let Some(target) = ToggleKeyTarget::from_str(&value) {
                self.toggle_key_target = target;
            }
        }
        // Trigger key name; trimmed, empty ignored. The retired `off_trigger_key` name is not
        // an alias: it is an unknown key, so `differs` rewrites the file without it (test:
        // `src/config/config/tests/extension_lists.rs::an_old_file_keeps_its_lists_and_loses_the_names_this_app_no_longer_writes`).
        if let Some(value) = ini.get(CONFIG_SECTION, "trigger_key") {
            let value = value.trim();
            if !value.is_empty() {
                self.trigger_key = value.to_string();
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "trigger_key_mode") {
            if let Some(mode) = TriggerKeyMode::from_str(&value) {
                self.trigger_key_mode = mode;
            }
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "trigger_key_enabled") {
            self.trigger_key_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "trigger_key_affect_pin_mode") {
            self.trigger_key_affect_pin_mode = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_enabled") {
            self.pin_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_always_on_top") {
            self.pin_always_on_top = value;
        }
        // Whether `pin_always_on_top` also applies to detached windows. Missing key keeps held
        // value (fresh default false, `DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW`): a
        // detached window keeps the on-top answer it was detached with.
        if let Ok(Some(value)) =
            ini.getboolcoerce(CONFIG_SECTION, "pin_always_on_top_affect_detached_window")
        {
            self.pin_always_on_top_affect_detached_window = value;
        }
        // Pin key name; trimmed, empty ignored. Unknown spellings are kept for the watcher
        // (`src/shell/key_input.rs::key_to_vk`) so a newer build can read a spelling an older
        // file already named instead of dropping it.
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_key") {
            let value = value.trim();
            if !value.is_empty() {
                self.pin_key = value.to_string();
            }
        }
        // Minimize target: `bubble` (default) or `taskbar` (`PinMinimizeTo::from_str`).
        // Unrecognised value => field keeps current/default `Bubble` (`DEFAULT_PIN_MINIMIZE_TO`).
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_minimize_to") {
            if let Some(target) = PinMinimizeTo::from_str(&value) {
                self.pin_minimize_to = target;
            }
        }
        // Pin caption detail: `filename_only`, `standard` (default), `verbose`
        // (`PinInfoMode::from_str`). Unrecognised value => keeps current/default `Standard`.
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_info_mode") {
            if let Some(mode) = PinInfoMode::from_str(&value) {
                self.pin_info_mode = mode;
            }
        }
        // Hover verbosity: `standard` (default), `verbose`, `extremely_detailed`
        // (`HoverInfoMode::from_str`). Unrecognised value => keeps current/default.
        if let Some(value) = ini.get(CONFIG_SECTION, "hover_info_mode") {
            if let Some(mode) = HoverInfoMode::from_str(&value) {
                self.hover_info_mode = mode;
            }
        }
        // Hover chrome style: `chrome_bar`, `chrome_bar_transparent`, `info_panel` (legacy
        // `preview_footer`), `none` (default, `DEFAULT_HOVER_CHROME_BAR`).
        if let Some(value) = ini.get(CONFIG_SECTION, "hover_chrome_bar") {
            if let Some(style) = HoverChromeBar::from_str(&value) {
                self.hover_chrome_bar = style;
            } else if let Some(mode) = InfoPanelMode::from_str(&value) {
                // Legacy `Preview Footer` mode names were written directly in
                // `hover_chrome_bar`: open as `InfoPanel` with that mode on both sides;
                // vertical coerces `SingleLine` -> `OneColumn` (`InfoPanelMode::for_vertical`
                // in `src/config/config/setting_types.rs`).
                self.hover_chrome_bar = HoverChromeBar::InfoPanel;
                self.hover_info_panel_horizontal = mode;
                self.hover_info_panel_vertical = mode.for_vertical();
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "hover_info_panel_position") {
            if let Some(position) = InfoPanelPosition::from_str(&value) {
                self.hover_info_panel_position = position;
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "hover_info_panel_horizontal") {
            if let Some(mode) = InfoPanelMode::from_str(&value) {
                self.hover_info_panel_horizontal = mode;
            }
        }
        // Vertical side has no `single_line` mode; `for_vertical` coerces it to `one_column`.
        if let Some(value) = ini.get(CONFIG_SECTION, "hover_info_panel_vertical") {
            if let Some(mode) = InfoPanelMode::from_str(&value) {
                self.hover_info_panel_vertical = mode.for_vertical();
            }
        }
        if let Ok(Some(value)) =
            ini.getboolcoerce(CONFIG_SECTION, "hover_info_panel_persist_in_pin_mode")
        {
            self.hover_info_panel_persist_in_pin_mode = value;
        }
        // Hover chrome transparency, UNIT: percent 0 (solid)..=100 (gone), clamped by
        // `sanitize_hover_chrome_transparency`.
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "hover_chrome_transparency") {
            if let Ok(value) = u32::try_from(value) {
                self.hover_chrome_transparency = sanitize_hover_chrome_transparency(value);
            }
        }
        // On focus loss: `nothing` (default) or `close` (`PinOutOfFocus::from_str`).
        // Unrecognised value => keeps current/default `Nothing`.
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_out_of_focus") {
            if let Some(choice) = PinOutOfFocus::from_str(&value) {
                self.pin_out_of_focus = choice;
            }
        }
        // Whether `Out of Focus -> Close` also closes always-on-top pins. Missing key keeps held
        // value (fresh default false, `DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP`), so they
        // stay standing.
        if let Ok(Some(value)) =
            ini.getboolcoerce(CONFIG_SECTION, "pin_out_of_focus_affect_always_on_top")
        {
            self.pin_out_of_focus_affect_always_on_top = value;
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_scaling_mode") {
            if let Some(mode) = PinScalingMode::from_str(&value) {
                self.pin_scaling_mode = mode;
            }
        }
        // Double-click centers the pin on its current screen. Missing key keeps held value
        // (fresh default true, `DEFAULT_PIN_DOUBLE_CLICK_CENTER`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_double_click_center") {
            self.pin_double_click_center = value;
        }
        // Double-click also resets size to the kind's scaling setting rather than keeping the
        // dragged size. Missing key keeps held value (fresh default true,
        // `DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_double_click_reset_size") {
            self.pin_double_click_reset_size = value;
        }
        // Pause playback while minimized to the bubble: `pin_pause_video` / `pin_pause_audio`,
        // the two `Pin Mode` `Pause on Minimize` switches. Missing keys keep held value (fresh
        // default true, `DEFAULT_PIN_PAUSE_VIDEO`, `DEFAULT_PIN_PAUSE_AUDIO`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_pause_video") {
            self.pin_pause_video = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_pause_audio") {
            self.pin_pause_audio = value;
        }
        // Pin update: follow file picked/selected while pinned (`pin_update_enabled`, default
        // true) and whether pointer hover also updates it (`pin_update_on_hover`, default false).
        // See `DEFAULT_PIN_UPDATE_ENABLED` / `DEFAULT_PIN_UPDATE_ON_HOVER`.
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_update_enabled") {
            self.pin_update_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_update_on_hover") {
            self.pin_update_on_hover = value;
        }
        // Update also brings the pin to front; default true (`DEFAULT_PIN_UPDATE_MOVE_TO_TOP`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_update_move_to_top") {
            self.pin_update_move_to_top = value;
        }
        // Per-anchor walk filters `pin_nav_{image,video,audio,others}` (`PinNavFileTypes`:
        // `all` | `category`; fresh defaults: image/video/audio `category`, others `all`).
        // Retired single key `pin_nav_file_types` seeds any anchor whose own key is absent; an
        // anchor key present with an unrecognised value keeps the current/default instead of
        // seeding. `to_ini` never writes the old key, so seeding happens once and `differs`
        // drops the line.
        let legacy = ini
            .get(CONFIG_SECTION, "pin_nav_file_types")
            .and_then(|value| PinNavFileTypes::from_str(&value));
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_nav_image") {
            if let Some(mode) = PinNavFileTypes::from_str(&value) {
                self.pin_nav_image = mode;
            }
        } else if let Some(mode) = legacy {
            self.pin_nav_image = mode;
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_nav_video") {
            if let Some(mode) = PinNavFileTypes::from_str(&value) {
                self.pin_nav_video = mode;
            }
        } else if let Some(mode) = legacy {
            self.pin_nav_video = mode;
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_nav_audio") {
            if let Some(mode) = PinNavFileTypes::from_str(&value) {
                self.pin_nav_audio = mode;
            }
        } else if let Some(mode) = legacy {
            self.pin_nav_audio = mode;
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_nav_others") {
            if let Some(mode) = PinNavFileTypes::from_str(&value) {
                self.pin_nav_others = mode;
            }
        } else if let Some(mode) = legacy {
            self.pin_nav_others = mode;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_ctrl_right_click_menu") {
            self.pin_ctrl_right_click_menu = value;
        }
        // Pin shortcut reach: `global`, `explorer_only`, `in_focus_only` (default
        // `DEFAULT_PIN_SHORTCUTS_MODE`) — the `Pin Mode -> Shortcuts` radio. `mode_key` wins,
        // else legacy `global_mode` (true -> Global, false -> ExplorerOnly), else
        // `explorer_only` (true -> ExplorerOnly, false -> Global). Legacy mirror fields keep a
        // present legacy key verbatim, else derive from the mode; runtime precedence for
        // hand-edited conflicts is `AppConfig::pin_shortcuts_mode_in_force` (legacy
        // `global_mode=true` forces Global over `mode_key`).
        let mode_key = ini
            .get(CONFIG_SECTION, "pin_shortcuts_mode")
            .and_then(|value| PinShortcutsMode::from_str(&value));
        let global_key = ini
            .getboolcoerce(CONFIG_SECTION, "pin_shortcuts_global_mode")
            .ok()
            .flatten();
        let explorer_key = ini
            .getboolcoerce(CONFIG_SECTION, "pin_shortcuts_explorer_only")
            .ok()
            .flatten();
        if let Some(choice) = mode_key {
            self.pin_shortcuts_mode = choice;
        } else if let Some(global) = global_key {
            self.pin_shortcuts_mode = if global {
                PinShortcutsMode::Global
            } else {
                PinShortcutsMode::ExplorerOnly
            };
        } else if let Some(explorer_only) = explorer_key {
            self.pin_shortcuts_mode = if explorer_only {
                PinShortcutsMode::ExplorerOnly
            } else {
                PinShortcutsMode::Global
            };
        }
        if let Some(global) = global_key {
            self.pin_shortcuts_global_mode = global;
        } else if mode_key.is_some() {
            self.pin_shortcuts_global_mode = self.pin_shortcuts_mode == PinShortcutsMode::Global;
        } else if let Some(explorer_only) = explorer_key {
            self.pin_shortcuts_global_mode = !explorer_only;
        }
        if let Some(explorer_only) = explorer_key {
            self.pin_shortcuts_explorer_only = explorer_only;
        } else if mode_key.is_some() {
            self.pin_shortcuts_explorer_only =
                self.pin_shortcuts_mode == PinShortcutsMode::ExplorerOnly;
        } else if let Some(global) = global_key {
            self.pin_shortcuts_explorer_only = !global;
        }
        // Whether the shortcut mode reaches always-on-top pins. Missing key keeps held value
        // (fresh default true, `DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP`).
        if let Ok(Some(value)) = ini.getboolcoerce(
            CONFIG_SECTION,
            "pin_shortcuts_global_mode_affect_always_on_top",
        ) {
            self.pin_shortcuts_global_mode_affect_always_on_top = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_shortcuts_prioritize") {
            self.pin_shortcuts_prioritize = value;
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_open_key") {
            let value = value.trim();
            if !value.is_empty() {
                self.pin_open_key = value.to_string();
            }
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "follow_cursor") {
            self.follow_cursor = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "bypass_placement") {
            self.bypass_placement = value;
        }
        // Avoidance: `off`, `filename` (default), `filename_column`, `details`
        // (`AvoidMode::from_str`). The retired boolean `avoid_filename` is not read; `differs`
        // rewrites the file without it.
        if let Some(value) = ini.get(CONFIG_SECTION, "avoid_mode") {
            if let Some(mode) = AvoidMode::from_str(&value) {
                self.avoid_mode = mode;
            }
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "same_file_rehover_delay_ms") {
            self.same_file_rehover_delay_ms = value;
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "settling_delay_ms") {
            self.settling_delay_ms = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "prioritize_keyboard") {
            self.prioritize_keyboard = value;
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "tick_ms") {
            self.tick_ms = sanitize_tick_ms(value);
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "spinner_delay_ms") {
            self.spinner_delay_ms = sanitize_spinner_delay_ms(value);
        }
        // Pin-zoom bounce settings; first parseable key wins. Retired aliases are read-only
        // (`to_ini` writes only `pin_zoom_bounce_*`, so `differs` drops them): ms <-
        // `pin_bounce_ms`, `zoom_bounce_ms`; gate <- `pin_zoom_bounce_enabled`,
        // `pin_bounce_gate`, `pin_bounce_enabled`, `bounce_gate`; speed <-
        // `pin_zoom_bounce_snap_ms`, `pin_bounce_speed_ms`, `bounce_speed_ms`, `bounce_ms`;
        // power <- `pin_bounce_power`, `pin_zoom_bounce_past`, `bounce_power`.
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "pin_zoom_bounce_ms") {
            self.pin_zoom_bounce_ms = sanitize_pin_zoom_bounce_ms(value);
        } else if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "pin_bounce_ms") {
            self.pin_zoom_bounce_ms = sanitize_pin_zoom_bounce_ms(value);
        } else if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "zoom_bounce_ms") {
            self.pin_zoom_bounce_ms = sanitize_pin_zoom_bounce_ms(value);
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_zoom_bounce_gate") {
            self.pin_zoom_bounce_gate = value;
        } else if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_zoom_bounce_enabled")
        {
            self.pin_zoom_bounce_gate = value;
        } else if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_bounce_gate") {
            self.pin_zoom_bounce_gate = value;
        } else if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_bounce_enabled") {
            self.pin_zoom_bounce_gate = value;
        } else if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "bounce_gate") {
            self.pin_zoom_bounce_gate = value;
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "pin_zoom_bounce_speed_ms") {
            self.pin_zoom_bounce_speed_ms = sanitize_pin_zoom_bounce_speed_ms(value);
        } else if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "pin_zoom_bounce_snap_ms") {
            self.pin_zoom_bounce_speed_ms = sanitize_pin_zoom_bounce_speed_ms(value);
        } else if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "pin_bounce_speed_ms") {
            self.pin_zoom_bounce_speed_ms = sanitize_pin_zoom_bounce_speed_ms(value);
        } else if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "bounce_speed_ms") {
            self.pin_zoom_bounce_speed_ms = sanitize_pin_zoom_bounce_speed_ms(value);
        } else if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "bounce_ms") {
            self.pin_zoom_bounce_speed_ms = sanitize_pin_zoom_bounce_speed_ms(value);
        }
        if let Ok(Some(value)) = ini.getfloat(CONFIG_SECTION, "pin_zoom_bounce_power") {
            self.pin_zoom_bounce_power = sanitize_pin_zoom_bounce_power(value as f32);
        } else if let Ok(Some(value)) = ini.getfloat(CONFIG_SECTION, "pin_bounce_power") {
            self.pin_zoom_bounce_power = sanitize_pin_zoom_bounce_power(value as f32);
        } else if let Ok(Some(value)) = ini.getfloat(CONFIG_SECTION, "pin_zoom_bounce_past") {
            self.pin_zoom_bounce_power = sanitize_pin_zoom_bounce_power(value as f32);
        } else if let Ok(Some(value)) = ini.getfloat(CONFIG_SECTION, "bounce_power") {
            self.pin_zoom_bounce_power = sanitize_pin_zoom_bounce_power(value as f32);
        }
        // Audio-card mark offset, UNIT: logical pixels clamped by
        // `sanitize_audio_mark_offset_y` (non-finite -> 0). Alias chain, first parseable wins;
        // retired aliases are read-only and dropped on rewrite (`differs`).
        let read_mark_offset = |key: &str| -> Option<f32> {
            ini.getfloat(CONFIG_SECTION, key)
                .ok()
                .flatten()
                .map(|v| v as f32)
                .or_else(|| {
                    ini.get(CONFIG_SECTION, key)
                        .and_then(|s| s.trim().parse::<f32>().ok())
                })
        };
        if let Some(value) = read_mark_offset("audio_mark_offset_y")
            .or_else(|| read_mark_offset("audio_mark_vertical_offset"))
            .or_else(|| read_mark_offset("audio_mark_y_offset"))
            .or_else(|| read_mark_offset("audio_mark_vertical_alignment"))
        {
            self.audio_mark_offset_y = sanitize_audio_mark_offset_y(value);
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "webp_playback_fps") {
            if let Ok(value) = u32::try_from(value) {
                self.webp_playback_fps = sanitize_webp_playback_fps(value);
            }
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "animated_fps_max") {
            if let Ok(value) = u32::try_from(value) {
                self.animated_fps_max = sanitize_animated_fps_max(value);
            }
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "image_cache_mb") {
            if let Ok(value) = u32::try_from(value) {
                self.image_cache_mb = sanitize_image_cache_mb(value);
            }
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "others_cache_mb") {
            if let Ok(value) = u32::try_from(value) {
                self.others_cache_mb = sanitize_others_cache_mb(value);
            }
        }
        // Backdrop behind pictures (and, by default, PDF pages, text frames and document
        // pages; `DEFAULT_IMAGE_BACKGROUND` in `src/config/config/setting_types.rs`). Retired
        // unified key `transparent_background` is not read; `differs` drops it on rewrite.
        if let Some(value) = ini.get(CONFIG_SECTION, "image_background") {
            if let Some(background) = TransparentBackground::from_str(&value) {
                self.image_background = background;
            }
        }
        // Metadata families: `metadata_exif` default true; `metadata_iptc`, `metadata_xmp`,
        // `metadata_c2pa`, `metadata_icc`, `metadata_maker_notes` default false
        // (`DEFAULT_METADATA_*`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "metadata_exif") {
            self.metadata_exif = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "metadata_iptc") {
            self.metadata_iptc = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "metadata_xmp") {
            self.metadata_xmp = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "metadata_c2pa") {
            self.metadata_c2pa = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "metadata_icc") {
            self.metadata_icc = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "metadata_maker_notes") {
            self.metadata_maker_notes = value;
        }
        // Backdrop of the band beside a zoomed-out pinned picture: window-level, not the file's
        // (`image_background`). `transparent` is not offered for a band (layered-window hit
        // test), so `sanitize_zoom_background` maps it to default `Black`
        // (`DEFAULT_ZOOM_BACKGROUND`).
        if let Some(value) = ini.get(CONFIG_SECTION, "zoom_background") {
            if let Some(background) = TransparentBackground::from_str(&value) {
                self.zoom_background = sanitize_zoom_background(background);
            }
        }
        // Backdrop for the Vector kind: one key for SVG documents (WebView2) and metafiles
        // (EMF/WMF, GDI replay). Retired `svg_background` key is not read; `differs` drops it.
        if let Some(value) = ini.get(CONFIG_SECTION, "vector_background") {
            if let Some(background) = TransparentBackground::from_str(&value) {
                self.vector_background = background;
            }
        }
        // Backdrop behind font specimens; default `White` (`DEFAULT_FONT_BACKGROUND`). Fonts are
        // their own kind, so only `font_background` is read.
        if let Some(value) = ini.get(CONFIG_SECTION, "font_background") {
            if let Some(background) = TransparentBackground::from_str(&value) {
                self.font_background = background;
            }
        }
        // Backdrop behind `.dds` textures: DDS has its own kind/key, so `image_background` is
        // untouched. Only `black`/`white` are offered; `transparent`/`checkerboard` map to
        // default `White` (`sanitize_dds_background`, `DEFAULT_DDS_BACKGROUND`).
        if let Some(value) = ini.get(CONFIG_SECTION, "dds_background") {
            if let Some(background) = TransparentBackground::from_str(&value) {
                self.dds_background = sanitize_dds_background(background);
            }
        }
        // Backdrop behind design documents (PSD etc.); own kind/key, default `Checkerboard`
        // (`DEFAULT_DESIGN_BACKGROUND`). `image_background` remains a picture setting.
        if let Some(value) = ini.get(CONFIG_SECTION, "design_background") {
            if let Some(background) = TransparentBackground::from_str(&value) {
                self.design_background = background;
            }
        }
        // Backdrop behind HTML pages: only `black`/`white`/`checkerboard` are offered;
        // `transparent` maps to default `White` via `sanitize_html_background`
        // (`DEFAULT_HTML_BACKGROUND`).
        if let Some(value) = ini.get(CONFIG_SECTION, "html_background") {
            if let Some(background) = TransparentBackground::from_str(&value) {
                self.html_background = sanitize_html_background(background);
            }
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "video_volume") {
            if let Ok(value) = u32::try_from(value) {
                self.video_volume = sanitize_volume(value);
            }
        }
        // Sound-card volume, UNIT: percent 0..=100 clamped by `sanitize_volume`; missing key
        // keeps held value (fresh default 10, `DEFAULT_AUDIO_VOLUME`), distinct from video's 0.
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "audio_volume") {
            if let Ok(value) = u32::try_from(value) {
                self.audio_volume = sanitize_volume(value);
            }
        }
        // Hover audio start position (`AudioSeek`: `remember` default, `start`, `middle`,
        // `random`; `DEFAULT_AUDIO_SEEK`). Unknown/missing value => keeps current/default.
        if let Some(value) = ini.get(CONFIG_SECTION, "audio_seek") {
            if let Some(seek) = AudioSeek::from_str(&value) {
                self.audio_seek = seek;
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "beat_hz") {
            if let Some(hz) = BeatHz::from_str(&value) {
                self.beat_hz = hz;
            }
        }
        // Pinned audio start position, same enum; default `Start` (`DEFAULT_PIN_MODE_AUDIO_SEEK`),
        // deliberately not the hover's `Remember`. Unknown/missing => keeps current/default.
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_mode_audio_seek") {
            if let Some(seek) = AudioSeek::from_str(&value) {
                self.pin_mode_audio_seek = seek;
            }
        }
        // Pinned audio end-of-file (`pin_mode_audio_end_of_file`: `pause` | `loop` default |
        // `continue`) and walk shuffle (`pin_mode_audio_shuffle`, default false). Unknown/
        // missing values keep current/default.
        //
        // Legacy seeding, once (old keys are never written back; `differs` drops them):
        // `pin_mode_audio_jump` via `retired_end_of_file` sets end + ORs shuffle;
        // `pin_mode_audio_loop=false` (only when both above are absent) => `Continue`;
        // `pin_mode_audio_jump_enabled=false` (after the shuffle key is read) => `Pause`.
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_mode_audio_end_of_file") {
            if let Some(end) = PinEndOfFile::from_str(&value) {
                self.pin_mode_audio_end_of_file = end;
            }
        } else if let Some(value) = ini.get(CONFIG_SECTION, "pin_mode_audio_jump") {
            if let Some((end, shuffle)) = retired_end_of_file(&value) {
                self.pin_mode_audio_end_of_file = end;
                self.pin_mode_audio_shuffle |= shuffle;
            }
        } else if let Ok(Some(looped)) = ini.getboolcoerce(CONFIG_SECTION, "pin_mode_audio_loop") {
            // Older pair: `pin_mode_audio_loop=false` => end-of-file `Continue`; its sibling
            // `pin_mode_audio_shuffle` is read as today's shuffle key below.
            if !looped {
                self.pin_mode_audio_end_of_file = PinEndOfFile::Continue;
            }
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_mode_audio_shuffle") {
            self.pin_mode_audio_shuffle = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_mode_audio_camera_follows")
        {
            self.pin_mode_audio_camera_follows = value;
        }
        if let Ok(Some(value)) =
            ini.getboolcoerce(CONFIG_SECTION, "pin_mode_audio_playlist_always_open")
        {
            self.pin_mode_audio_playlist_always_open = value;
        }
        // Master-switch era: `pin_mode_audio_jump_enabled=false` => end-of-file `Pause`.
        if let Ok(Some(false)) = ini.getboolcoerce(CONFIG_SECTION, "pin_mode_audio_jump_enabled") {
            self.pin_mode_audio_end_of_file = PinEndOfFile::Pause;
        }
        // Pinned video end-of-file (`loop` default) and shuffle (default false); same legacy
        // `pin_mode_video_jump` / `pin_mode_video_jump_enabled=false` seeding as audio.
        if let Some(value) = ini.get(CONFIG_SECTION, "pin_mode_video_end_of_file") {
            if let Some(end) = PinEndOfFile::from_str(&value) {
                self.pin_mode_video_end_of_file = end;
            }
        } else if let Some(value) = ini.get(CONFIG_SECTION, "pin_mode_video_jump") {
            if let Some((end, shuffle)) = retired_end_of_file(&value) {
                self.pin_mode_video_end_of_file = end;
                self.pin_mode_video_shuffle |= shuffle;
            }
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_mode_video_shuffle") {
            self.pin_mode_video_shuffle = value;
        }
        // Pinned image walk shuffle; default false = folder order
        // (`DEFAULT_PIN_MODE_IMAGE_SHUFFLE`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pin_mode_image_shuffle") {
            self.pin_mode_image_shuffle = value;
        }
        if let Ok(Some(false)) = ini.getboolcoerce(CONFIG_SECTION, "pin_mode_video_jump_enabled") {
            self.pin_mode_video_end_of_file = PinEndOfFile::Pause;
        }
        // Hovered video/audio loop (`video_loop`, `audio_loop`; default true). Falls back to the
        // retired `video_jump_enabled` / `audio_jump_enabled` names when the new key is absent;
        // `differs` drops the old line on rewrite.
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "video_loop") {
            self.video_loop = value;
        } else if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "video_jump_enabled") {
            self.video_loop = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "audio_loop") {
            self.audio_loop = value;
        } else if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "audio_jump_enabled") {
            self.audio_loop = value;
        }
        // Loudness normalization for sounds; default false (`DEFAULT_NORMALIZE_VOLUME`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "normalize_volume") {
            self.normalize_volume = value;
        }
        // Video soundtrack normalization; default false (`DEFAULT_NORMALIZE_VIDEO_VOLUME`) —
        // measured only when asked for.
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "normalize_video_volume") {
            self.normalize_video_volume = value;
        }
        // Whether a knob-set volume persists for later previews of the same kind
        // (`remember_audio_volume`, `remember_video_volume`), both default true
        // (`DEFAULT_REMEMBER_AUDIO_VOLUME`, `DEFAULT_REMEMBER_VIDEO_VOLUME`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "remember_audio_volume") {
            self.remember_audio_volume = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "remember_video_volume") {
            self.remember_video_volume = value;
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "preview_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.preview_scale = scale;
            }
        }
        // Video scale (`PreviewScale::from_str`; default 100% of the film's own size,
        // `DEFAULT_VIDEO_SCALE`). Not seeded from `preview_scale`; missing key keeps held value.
        if let Some(value) = ini.get(CONFIG_SECTION, "video_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.video_scale = scale;
            }
        }
        // Audio-card scale: `PreviewScale::from_audio_str`, UNIT: percent of display room,
        // clamped 1..=100; `0` -> default 10% (`DEFAULT_AUDIO_SCALE`,
        // `sanitize_audio_scale_percent`). Unrecognised value => keeps current/default.
        if let Some(value) = ini.get(CONFIG_SECTION, "audio_scale") {
            if let Some(scale) = PreviewScale::from_audio_str(&value) {
                self.audio_scale = scale;
            }
        }
        // Animated-picture scale (`PreviewScale::from_str`; default 100% of file size,
        // `DEFAULT_ANIMATED_SCALE`).
        if let Some(value) = ini.get(CONFIG_SECTION, "animated_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.animated_scale = scale;
            }
        }
        // Vector drawing scale, one setting for SVG (WebView2) and metafiles (GDI replay);
        // default `FitToScreen` (`DEFAULT_VECTOR_SCALE`). Percent is of the display room, not
        // the drawing's own size. Retired `svg_scale` is ignored and dropped by `differs`.
        if let Some(value) = ini.get(CONFIG_SECTION, "vector_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.vector_scale = scale;
            }
        }
        // Ebook/PDF page scale (`PreviewScale::from_str`; default `FitToScreen`,
        // `DEFAULT_EBOOK_SCALE`); percent is of the display room, one setting per document kind.
        if let Some(value) = ini.get(CONFIG_SECTION, "ebook_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.ebook_scale = scale;
            }
        }
        // Document scale (`PreviewScale::from_str`; default `FitToScreen`,
        // `DEFAULT_DOCUMENT_SCALE`): one setting for both Document halves (app-exported page
        // or render-engine page); percent is of the display room.
        if let Some(value) = ini.get(CONFIG_SECTION, "document_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.document_scale = scale;
            }
        }
        // Font-specimen scale (`PreviewScale::from_str`; default `Percent(50)`,
        // `DEFAULT_FONT_SCALE`), a share of the display room the specimen box takes
        // (`src/readers/font_preview/`).
        if let Some(value) = ini.get(CONFIG_SECTION, "font_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.font_scale = scale;
            }
        }
        // Design-document scale (`PreviewScale::from_str`; default `FitToScreen`,
        // `DEFAULT_DESIGN_SCALE`), a share of the display room for the file's embedded picture.
        if let Some(value) = ini.get(CONFIG_SECTION, "design_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.design_scale = scale;
            }
        }
        // Model scale (`PreviewScale::from_str`; default `FitToScreen`, `DEFAULT_MODEL_SCALE`),
        // a share of the display room for the f3d-rendered picture; a scene has no own size.
        if let Some(value) = ini.get(CONFIG_SECTION, "model_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.model_scale = scale;
            }
        }
        // Text-page scale (`PreviewScale::from_str`; default `FitToScreen`,
        // `DEFAULT_TEXT_SCALE`), a share of the display room it is measured in (no own size).
        // Missing key keeps held value (fresh default).
        if let Some(value) = ini.get(CONFIG_SECTION, "text_scale") {
            if let Some(scale) = PreviewScale::from_str(&value) {
                self.text_scale = scale;
            }
        }
        // `.ttc` collection face for the font specimen: 1-based (`1` = first face), clamped
        // to `1..=10` by `sanitize_ttc_face` (`DEFAULT_TTC_FACE`..=`MAX_TTC_FACE`). Hand-edited
        // Advanced key, no tray row; `src/readers/font_preview/specimen.rs::configured_face`
        // subtracts 1 for indexing.
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "ttc_face") {
            if let Ok(value) = u32::try_from(value) {
                self.ttc_face = sanitize_ttc_face(value);
            }
        }
        // Theme: built-in name, `custom:<file-stem>`, or a bare stem resolved against the
        // `theme` folder (`src/config/config/setting_types.rs::TextTheme::resolve`).
        // Unrecognised value leaves the held theme; `custom:<missing>` is kept so the choice
        // survives a temporarily missing file.
        if let Some(value) = ini.get(CONFIG_SECTION, "theme") {
            if let Some(theme) = TextTheme::resolve(&value) {
                self.theme = theme;
            }
        }
        // Language code kept as written (trimmed; empty -> `"system"` via `sanitize_language`),
        // not resolved here. `src/lang/mod.rs::resolve` maps unknown codes to English for
        // display while the file keeps the code (same pattern as an unreadable `custom:` theme
        // name).
        if let Some(value) = ini.get(CONFIG_SECTION, "language") {
            self.language = sanitize_language(&value);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "markdown_mode") {
            if let Some(mode) = MarkdownMode::from_str(&value) {
                self.markdown_mode = mode;
            }
        }
        // Render `.htm`/`.html` in WebView2 instead of the text preview; default false
        // (`DEFAULT_RENDER_HTML`). Absent key keeps current/default (text markup).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "render_html") {
            self.render_html = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "image_preview_enabled") {
            self.image_preview_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "video_preview_enabled") {
            self.video_preview_enabled = value;
        }
        // Per-kind preview switches (`Preview Types`); absent key keeps current/default (all
        // default true in `AppConfig::default`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "audio_preview_enabled") {
            self.audio_preview_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "text_preview_enabled") {
            self.text_preview_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "ebook_preview_enabled") {
            self.ebook_preview_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "archive_preview_enabled") {
            self.archive_preview_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "document_preview_enabled") {
            self.document_preview_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "font_preview_enabled") {
            self.font_preview_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "design_preview_enabled") {
            self.design_preview_enabled = value;
        }
        // Vector kind preview switch; absent key keeps current/default (true).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "vector_preview_enabled") {
            self.vector_preview_enabled = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "f3d_preview_enabled") {
            self.f3d_preview_enabled = value;
        }
        // Engine-page disk cache budget, UNIT: MB (clamped 0..=131072 by
        // `sanitize_document_cache_mb`). One budget replaced `libre_cache_mb` +
        // `office_cache_mb`: when `document_cache_mb` is absent, the legacy keys seed it with
        // the larger of the two (sanitized); legacy keys are never written back (`differs`).
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "document_cache_mb") {
            if let Ok(value) = u32::try_from(value) {
                self.document_cache_mb = sanitize_document_cache_mb(value);
            }
        } else {
            let older = ["libre_cache_mb", "office_cache_mb"]
                .iter()
                .filter_map(|key| ini.getuint(CONFIG_SECTION, key).ok().flatten())
                .filter_map(|value| u32::try_from(value).ok())
                .map(sanitize_document_cache_mb)
                .max();
            if let Some(value) = older {
                self.document_cache_mb = value;
            }
        }
        // Developed-picture disk cache budget, UNIT: MB (clamp 0..=131072). Separate from
        // `document_cache_mb` (pages): holds PNGs written by the image engine
        // (`src/engines/document_cache.rs`).
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "image_disk_cache_mb") {
            if let Ok(value) = u32::try_from(value) {
                self.image_disk_cache_mb = sanitize_image_disk_cache_mb(value);
            }
        }
        // General disk cache budget, UNIT: MB (clamp 0..=131072): extracted subtitle files +
        // fonts and audio-track memo files
        // (`src/ui/preview_window/subtitle_files.rs::general_folder`).
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "general_disk_cache_mb") {
            if let Ok(value) = u32::try_from(value) {
                self.general_disk_cache_mb = sanitize_general_disk_cache_mb(value);
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "office_engine") {
            if let Some(engine) = OfficeEngine::from_str(&value) {
                self.office_engine = engine;
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "office_fallback") {
            if let Some(fallback) = OfficeFallback::from_str(&value) {
                self.office_fallback = fallback;
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "video_engine") {
            if let Some(engine) = VideoEngine::from_str(&value) {
                self.video_engine = engine;
            }
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "video_engine_fallback") {
            self.video_engine_fallback = value;
        }
        // Program paths (same 8 `*_path` keys as `to_ini`): trimmed by `sanitize_program_path`;
        // empty/absent = no pick -> each resolver falls back to the first detected install
        // (`DEFAULT_MPV_PATH` etc. in `src/config/config/defaults.rs`).
        if let Some(value) = ini.get(CONFIG_SECTION, "mpv_path") {
            self.mpv_path = sanitize_program_path(&value);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "ffmpeg_path") {
            self.ffmpeg_path = sanitize_program_path(&value);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "f3d_path") {
            self.f3d_path = sanitize_program_path(&value);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "libreoffice_path") {
            self.libreoffice_path = sanitize_program_path(&value);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "onlyoffice_path") {
            self.onlyoffice_path = sanitize_program_path(&value);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "wordcraft_path") {
            self.wordcraft_path = sanitize_program_path(&value);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "gridcraft_path") {
            self.gridcraft_path = sanitize_program_path(&value);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "deckcraft_path") {
            self.deckcraft_path = sanitize_program_path(&value);
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "video_subtitles") {
            self.video_subtitles = value;
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "video_engine_idle") {
            if let Some(idle) = EngineIdle::from_str(&value) {
                self.video_engine_idle = idle;
            }
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "f3d_idle") {
            if let Some(idle) = EngineIdle::from_str(&value) {
                self.f3d_idle = idle;
            }
        }
        self.office_engine_idle =
            engine_idle_from_ini(ini, "office_engine_idle", "office_engine_persistent");
        // One Office TTL replaced `libreoffice_idle`: if neither `office_engine_idle` nor
        // legacy `office_engine_persistent` is present, `libreoffice_idle`/
        // `libreoffice_persistent` seed the shared setting. `office_engine_idle` wins when
        // both exist; `libreoffice_idle` is never written back (`differs` drops it).
        let office_idle_named = ini.get(CONFIG_SECTION, "office_engine_idle").is_some()
            || matches!(
                ini.getboolcoerce(CONFIG_SECTION, "office_engine_persistent"),
                Ok(Some(_))
            );
        if !office_idle_named {
            self.office_engine_idle =
                engine_idle_from_ini(ini, "libreoffice_idle", "libreoffice_persistent");
        }
        self.webview_idle = engine_idle_from_ini(ini, "webview_idle", "webview_persistent");
        // PDF viewer idle: absent/unrecognised key -> `Away` (unlike `webview_idle`, which
        // goes through `engine_idle_from_ini`).
        self.webview_pdf_idle = ini
            .get(CONFIG_SECTION, "webview_pdf_idle")
            .and_then(|value| EngineIdle::from_str(&value))
            .unwrap_or(EngineIdle::Away);
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "afk_timer_seconds") {
            self.afk_timer_seconds = sanitize_afk_timer_secs(value);
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "engine_give_up_seconds") {
            self.engine_give_up_seconds = sanitize_engine_give_up_secs(value);
        }
        // Whether the away timer also flushes this app's own memory caches as well as its
        // engines (`DEFAULT_RESPECT_AWAY_TIMER` = true; tray `Performance -> Memory -> Respect
        // Away Timer`). WHY its own switch: it gates the timer's reach, not a cache size
        // (`src/app/away_flush.rs`).
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "respect_away_timer") {
            self.respect_away_timer = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "video_hw_accel") {
            self.video_hw_accel = value;
        }
        // Decode/read budget, UNIT: GB (float; `0.5` valid; bytes = value * 1024^3). Read via
        // `getfloat`, then `sanitize_decode_budget_gb` (non-finite/<=0 -> 1.0, clamp
        // 0.25..=64.0).
        if let Ok(Some(value)) = ini.getfloat(CONFIG_SECTION, "decode_budget_gb") {
            self.decode_budget_gb = sanitize_decode_budget_gb(value as f32);
        }
        if let Ok(Some(value)) = ini.getuint(CONFIG_SECTION, "animated_webp_budget_mb") {
            self.animated_webp_budget_mb = sanitize_animated_webp_budget_mb(value as u32);
        }
        // Tone-map curve by name (`Curve::from_str`, `src/readers/tone_map.rs`). Unknown name
        // leaves the field as held (default `Reinhard`, `DEFAULT_HDR_TONE_MAP`).
        if let Some(value) = ini.get(CONFIG_SECTION, "hdr_tone_map") {
            if let Some(curve) = Curve::from_str(&value) {
                self.hdr_tone_map = curve;
            }
        }
        if let Ok(Some(value)) = ini.getfloat(CONFIG_SECTION, "hdr_exposure") {
            self.hdr_exposure = sanitize_hdr_exposure(value as f32);
        }
        if let Some(value) = ini.get(CONFIG_SECTION, "text_font_scale") {
            if let Some(scale) = parse_text_font_scale(&value) {
                self.text_font_scale_percent = scale;
            }
        }
        if let Ok(Some(value)) = ini.getfloat(CONFIG_SECTION, "text_scroll_far_edge_grace_pixels") {
            self.text_scroll_far_edge_grace_pixels =
                sanitize_text_scroll_far_edge_grace_pixels(value as f32);
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "text_show_extensionless") {
            self.text_show_extensionless = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "text_dont_preview_secrets") {
            self.text_dont_preview_secrets = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pdf_autofocus") {
            self.pdf_autofocus = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "pdf_full_mode") {
            self.pdf_full_mode = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "solo_pin_mode") {
            self.solo_pin_mode = value;
        }
        if let Ok(Some(value)) = ini.getboolcoerce(CONFIG_SECTION, "custom_preview_enabled") {
            self.custom_preview_enabled = value;
        }
        // Global exclusion list (`excluded_extensions`, comma-separated; sanitized by
        // `lists::sanitize_archive_extension_list`). Absent/empty -> empty list (nothing
        // excluded). Legacy `exclude_extensions` alias is read when the new key is absent;
        // `to_ini` writes only the new key, so `differs` rewrites and drops the old line.
        if let Some(value) = ini
            .get(CONFIG_SECTION, "excluded_extensions")
            .or_else(|| ini.get(CONFIG_SECTION, "exclude_extensions"))
        {
            self.excluded_extensions = lists::sanitize_archive_extension_list(&value);
        }
        // Extension lists read by the row table (`src/formats/lists/list_store.rs::read_all`).
        // CONTRACT: list key present (even empty) -> sanitized value kept; empty = user emptied
        // it. Key absent -> built-in list (`List::read`), which `differs` then sees as missing
        // and writes.
        //
        // Older built-in lists are repaired before this read by
        // `src/formats/lists/list_store.rs::repair_older_lists` (`List::repaired` rows, matched
        // against `before` snapshots: svg/svgz moved to vector, codec formats + dds added to
        // image, entry order canonicalized, etc.); that walk is row data, not part of this read.
        lists::read_all(ini, self);
        // Custom previews are separate `[custom:<name>]` sections, not `[settings]` keys; each
        // section is one preset (`src/config/config/custom_presets.rs::read_all`), ordered by
        // `custom_preset_order` (`PRESET_ORDER_KEY`). The read replaces the held preset list.
        super::custom_presets::read_all(ini, self);
    }
}

/// Keys written to `[settings]` that `apply_ini` never reads into an `AppConfig` field.
///
/// Exempted from
/// `src/config/config/tests/persistence.rs::every_key_the_file_writes_is_a_key_the_file_reads`.
/// `config_version`/`min_reader` are file-shape stamps consumed by `migrate` (`Stated::of`);
/// `custom_preset_order` orders the `[custom:*]` sections inside `custom_presets::read_all`.
#[cfg(test)]
pub(crate) const KEYS_NOTHING_READS: &[&str] = &[
    migrate::CURRENT_VERSION_KEY,
    migrate::MIN_READER_KEY,
    // Order of the `[custom:<name>]` sections; read by `custom_presets::read_all` to sort
    // presets, not stored in an `AppConfig` field.
    super::custom_presets::PRESET_ORDER_KEY,
];

/// Resolve an engine idle time from `*_idle` plus legacy `*_persistent` keys.
///
/// CONTRACT: `*_persistent=false` -> `EngineIdle::Away` (ignores `*_idle`);
/// `*_persistent=true` -> `*_idle` if parseable, else `EngineIdle::Indefinite`; key absent ->
/// `*_idle` if parseable, else `EngineIdle::Away`. `*_persistent` is read-only legacy; `to_ini`
/// never writes it (test:
/// `src/config/config/tests/persistence.rs::an_engine_persistent_switch_is_read_as_the_ttl_item_it_meant`).
fn engine_idle_from_ini(ini: &Ini, idle_key: &str, persistent_key: &str) -> EngineIdle {
    let idle = ini
        .get(CONFIG_SECTION, idle_key)
        .and_then(|value| EngineIdle::from_str(&value));

    match ini.getboolcoerce(CONFIG_SECTION, persistent_key) {
        Ok(Some(false)) => EngineIdle::Away,
        Ok(Some(true)) => idle.unwrap_or(EngineIdle::Indefinite),
        _ => idle.unwrap_or(EngineIdle::Away),
    }
}

/// Decode a retired `pin_mode_*_jump` value. `shuffle`/`random` -> `(Continue, true)` (random
/// next = `Continue` + shuffle on); anything else via `PinEndOfFile::from_str` -> `(end,
/// false)`; unrecognised -> `None` (leaves the held setting unchanged).
fn retired_end_of_file(value: &str) -> Option<(PinEndOfFile, bool)> {
    match value.trim().to_ascii_lowercase().as_str() {
        "shuffle" | "random" => Some((PinEndOfFile::Continue, true)),
        _ => PinEndOfFile::from_str(value).map(|end| (end, false)),
    }
}
