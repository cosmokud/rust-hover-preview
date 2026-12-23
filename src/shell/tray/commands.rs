//! What a click on a row of the tray does.
//!
//! One function per command the tray hands out, each of which writes one setting and then
//! tells whatever else reads it. Most of them rebuild nothing: a setting whose truth lives
//! somewhere other than the configuration file is told about the change directly, and one
//! that is read per hover or per frame needs nothing said at all - the next hover answers
//! for itself. The ones that do rebuild are the backdrops, where what stands behind a preview
//! is part of the frame it was composited into, and `toggle_preview_type`, which takes the
//! engine behind a kind of preview with it.
//!
//! The commands are split by which of the two shapes a row has, and this file is the seam
//! between them rather than a list of its own:
//!
//! - `setters` — the rows that name a value, which turn the position an item was listed at
//!   into the choice it stands for and write that. The four lookups that answer the question
//!   the other way live beside them.
//! - `toggles` — the rows that throw a switch, which read the setting and put it the other
//!   way, from the machine itself where the machine is what keeps the truth.
//!
//! Both are re-exported here under the names they had before the split, so the window proc
//! in `event_loop`, the submenu that opens a page, and the tests in `tray::tests` all reach
//! the same paths they always did. The ids that name these are in `tray::ids`.

mod restore;
mod setters;
mod toggles;

// The one row that is a command rather than a setting: `Restore Pin Mode`, which asks the pin for
// something and writes nothing (see `restore`).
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

// The four that turn an id back into the choice it was listed for. No window proc asks for
// one of these — a submenu that lists a range of ids knows what its own range means — so the
// only reader is `tray::tests`, which checks a listed table against what this answers with.
#[cfg(test)]
pub(super) use setters::{audio_seek_at, avoid_mode_at, bitmap_scale_at, timing_delay_at};
