//! Command handlers for tray rows: re-export seam over the `commands/` submodules.
//!
//! - `commands/restore.rs` — `restore_pin_mode`: one-shot `PreviewMessage::PinRestore` ask to the
//!   preview thread; writes no setting.
//! - `commands/setters.rs` — rows that name a value or run a pin action (`set_*`, `browse_*`, `open_*`,
//!   `merge_language_file`, `use_builtin_language`, resets, `toggle_loop`/`toggle_pin_*`/
//!   `toggle_bypass_placement`/`toggle_custom_preview_enabled`), plus the four id-to-choice lookups
//!   (`audio_seek_at`, `avoid_mode_at`, `bitmap_scale_at`, `timing_delay_at`); `PinShuffle` is its payload.
//! - `commands/toggles.rs` — rows that flip a switch (`toggle_*`, startup/run-as-admin machine writes,
//!   `toggle_by_the_toggle_key`, `toggle_pin_always_on_top`); `MetadataFamily` is its payload.
//!
//! Handlers mutate `CONFIG` through `config::commit_config`/`config::publish_config_change` and send
//! follow-up `PreviewMessage`s where needed (`Refresh`, `RefreshTypes`, `PinChanged`, `TrimCaches`,
//! `TrayVolume`, `ForgetVideoGeometry`, `StopEngines`, `HideHtmlPage`) directly or via seam helpers
//! (`refresh_preview`, `refresh_preview_types`, `refresh_pin`, `refresh_render_html`, `trim_subtitle_cache`).
//! Re-exported names are the import paths for `src/shell/tray/event_loop.rs` (window proc),
//! `src/shell/tray/submenus.rs` (`open_link` user) and `src/shell/tray/tests.rs`; ids and menu tables
//! live in `src/shell/tray/ids.rs`.

mod restore;
mod setters;
mod toggles;

// The one row that is a command rather than a setting: `Restore Pin Mode` asks the preview to restore
// the pin and writes nothing (`src/shell/tray/commands/restore.rs::restore_pin_mode`).
pub(super) use restore::restore_pin_mode;

#[allow(unused_imports)]
pub(super) use setters::{
    browse_artcraft_engine_path, browse_ffmpeg_path, browse_mpv_path, browse_office_engine_path,
    merge_language_file, open_config_file, open_language_folder, open_link, reset_lists_from_tray,
    reset_settings_from_tray, set_afk_timer, set_animated_scale, set_animated_webp_budget_mb,
    set_artcraft_engine_path, set_audio_scale, set_audio_seek, set_audio_volume, set_avoid_mode,
    set_dds_background, set_decode_budget_gb, set_design_background, set_design_scale,
    set_document_cache_mb, set_document_scale, set_ebook_scale, set_f3d_idle, set_ffmpeg_path,
    set_follow_cursor, set_font_background, set_font_scale, set_general_disk_cache_mb,
    set_hover_chrome_bar, set_hover_delay, set_hover_info_mode, set_hover_info_panel_mode,
    set_hover_info_panel_position, set_html_background, set_image_background, set_image_cache_mb,
    set_image_disk_cache_mb, set_language_from_menu, set_language_system, set_markdown_mode,
    set_model_scale, set_mpv_engine_idle, set_mpv_path, set_office_engine, set_office_engine_idle,
    set_office_engine_path, set_office_fallback, set_others_cache_mb, set_pin_end_of_file,
    set_pin_info_mode, set_pin_minimize_to, set_pin_mode_audio_seek, set_pin_nav_audio,
    set_pin_nav_image, set_pin_nav_others, set_pin_nav_video, set_pin_out_of_focus,
    set_pin_scaling_mode, set_pin_shortcuts_explorer_only, set_pin_shortcuts_global_mode,
    set_pin_shortcuts_in_focus_only, set_pin_shortcuts_mode, set_preview_mode, set_preview_scale,
    set_same_file_rehover_delay, set_settling_delay, set_text_font_scale, set_text_scale,
    set_theme, set_theme_from_menu, set_tick_ms, set_toggle_key_target, set_trigger_key_mode,
    set_vector_background, set_vector_scale, set_video_engine, set_video_scale, set_video_volume,
    set_webview_idle, set_webview_pdf_idle, set_zoom_background, toggle_bypass_placement,
    toggle_custom_preview_enabled, toggle_loop, toggle_pin_camera_follows,
    toggle_pin_playlist_always_open, toggle_pin_shuffle, use_builtin_language, PinShuffle,
};
pub(crate) use toggles::toggle_by_the_toggle_key;
pub(crate) use toggles::toggle_pin_always_on_top;
#[allow(unused_imports)]
pub(super) use toggles::{
    toggle_arke_previews, toggle_browse_dialog_preview, toggle_check_for_updates,
    toggle_elevate_hand_offs, toggle_everything_previews, toggle_gpui_app_previews,
    toggle_hover_info_panel_persist_in_pin_mode, toggle_metadata, toggle_normalize_video_volume,
    toggle_normalize_volume, toggle_pdf_autofocus, toggle_pdf_full_mode,
    toggle_pin_always_on_top_affect_detached_window, toggle_pin_ctrl_right_click_menu,
    toggle_pin_out_of_focus_affect_always_on_top, toggle_pin_pause_audio, toggle_pin_pause_video,
    toggle_pin_shortcuts_explorer_only, toggle_pin_shortcuts_global_mode,
    toggle_pin_shortcuts_global_mode_affect_always_on_top, toggle_pin_shortcuts_in_focus_only,
    toggle_pin_shortcuts_prioritize, toggle_pin_update_enabled, toggle_pin_update_move_to_top,
    toggle_pin_update_on_hover, toggle_preview_type, toggle_prioritize_keyboard,
    toggle_q_dir_previews, toggle_remember_audio_volume, toggle_remember_video_volume,
    toggle_render_html, toggle_respect_away_timer, toggle_run_as_administrator,
    toggle_rustyfiles_previews, toggle_silent_auto_update, toggle_solo_pin_mode, toggle_startup,
    toggle_text_dont_preview_secrets, toggle_text_show_extensionless,
    toggle_trigger_key_affect_pin_mode, toggle_trigger_key_enabled, toggle_video_engine_fallback,
    toggle_video_hw_accel, toggle_video_subtitles, MetadataFamily,
};

// Lookups that turn a submenu id back into the choice it listed. No window proc asks for one — submenu
// ranges are dispatched with their own base arithmetic (`src/shell/tray/event_loop.rs`) — so the only
// external readers are the table-vs-lookup checks in `src/shell/tray/tests.rs`; the setters also call
// them internally.
#[cfg(test)]
pub(super) use setters::{audio_seek_at, avoid_mode_at, bitmap_scale_at, timing_delay_at};
