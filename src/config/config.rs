//! Configuration facade: everything the app reads settings from, reached as `config::config`.
//!
//! WHY the doubled path: `src/config.rs` declares
//! `#[allow(clippy::module_inception)] pub(crate) mod config;`; renaming it would churn every
//! import site for a lint about the name.
//!
//! The modules below are the implementation; readers, engines and tray rows import their names
//! from here (re-exported below) and need not know which file defines them:
//!
//! - [`app_config`] — [`AppConfig`], its fields, and `Default` values.
//! - [`custom_presets`] — custom preview presets: launch-argument parsing/validation and
//!   program/path sanitizing.
//! - [`defaults`] — setting defaults, bounds, sanitizers, and cache/decode-budget helpers.
//! - [`engines_in_effect`] — latched video/Office engine choices for the current preview.
//! - [`ini_mapping`] — INI mapping: `to_ini` writer, `differs` comparison, `apply_ini` reader.
//! - [`migrate`] — `config_version`/`min_reader` stamps and migration steps.
//! - [`setting_types`] — setting value enums/types, INI spellings, background sanitizers.
//! - [`settings_io`] — `config.ini` path/read/write, heading order, reset markers, test folder
//!   guard.

mod app_config;
mod custom_presets;
mod defaults;
mod engines_in_effect;
mod ini_mapping;
mod migrate;
mod setting_types;
mod settings_io;

pub use app_config::AppConfig;
#[allow(unused_imports)]
pub use custom_presets::parse_arguments;
#[cfg(test)]
pub(crate) use custom_presets::read_all as custom_presets_read_for_test;
pub use custom_presets::{
    build_launch_args_with, preset_for as custom_preset_for, sanitize_arguments,
    sanitize_program_input, CustomCaptureTechnique, CustomChildDepth, CustomChildScope,
    CustomPathMethod, CustomPictureWindow, CustomPlacement, CustomPreset, CustomPromotionTechnique,
    CustomScaling, CustomSiblingWindows, CustomWindowMode, COMPARABLE_AREA_PERCENT, MAX_PRESETS,
};
pub use engines_in_effect::{
    latch_engines, office_engine_in_effect, office_fallback_in_effect, video_engine_in_effect,
};
#[cfg(test)]
pub(crate) use ini_mapping::KEYS_NOTHING_READS;

// Keep the full historical re-export surface of `defaults` (used or not). `allow(unused_imports)`
// is needed because in a binary crate a re-export with no current caller trips the unused lint;
// that reflects today's callers, not whether the name belongs in the facade.
#[allow(unused_imports)]
pub use defaults::{
    animated_webp_budget_bytes, decode_budget_bytes, engine_give_up, frame_bytes_within_budget,
    image_decode_limits, others_cache_limit_bytes, read_within_budget, sanitize_animated_fps_max,
    sanitize_animated_webp_budget_mb, sanitize_audio_mark_offset_y, sanitize_decode_budget_gb,
    sanitize_document_cache_mb, sanitize_engine_give_up_secs, sanitize_general_disk_cache_mb,
    sanitize_hdr_exposure, sanitize_image_cache_mb, sanitize_image_disk_cache_mb,
    sanitize_language, sanitize_others_cache_mb, sanitize_pin_zoom_bounce_ms,
    sanitize_pin_zoom_bounce_power, sanitize_pin_zoom_bounce_speed_ms, sanitize_program_path,
    sanitize_spinner_delay_ms, sanitize_text_font_scale_percent,
    sanitize_text_scroll_far_edge_grace_pixels, sanitize_tick_ms, sanitize_ttc_face,
    sanitize_update_check_hours, sanitize_volume, sanitize_webp_playback_fps,
    DEFAULT_AFK_TIMER_SECS, DEFAULT_ANIMATED_FPS_MAX, DEFAULT_ANIMATED_SCALE_PERCENT,
    DEFAULT_ANIMATED_WEBP_BUDGET_MB, DEFAULT_ARKE_PREVIEWS, DEFAULT_AUDIO_MARK_OFFSET_Y,
    DEFAULT_AUDIO_SCALE_PERCENT, DEFAULT_AUDIO_VOLUME, DEFAULT_BROWSE_DIALOG_PREVIEW_ENABLED,
    DEFAULT_CHECK_FOR_UPDATES, DEFAULT_DECODE_BUDGET_GB, DEFAULT_DOCUMENT_CACHE_MB,
    DEFAULT_ENGINE_GIVE_UP_SECS, DEFAULT_EVERYTHING_PREVIEWS, DEFAULT_F3D_PATH,
    DEFAULT_FFMPEG_PATH, DEFAULT_FONT_SCALE_PERCENT, DEFAULT_GENERAL_DISK_CACHE_MB,
    DEFAULT_GPUI_APP_PREVIEWS, DEFAULT_HDR_EXPOSURE, DEFAULT_HDR_TONE_MAP, DEFAULT_HOVER_DELAY_MS,
    DEFAULT_IMAGE_CACHE_MB, DEFAULT_IMAGE_DISK_CACHE_MB, DEFAULT_LANGUAGE, DEFAULT_MPV_PATH,
    DEFAULT_NORMALIZE_VIDEO_VOLUME, DEFAULT_NORMALIZE_VOLUME, DEFAULT_OFFICE_ENGINE,
    DEFAULT_OFFICE_FALLBACK, DEFAULT_ONLYOFFICE_PATH, DEFAULT_OTHERS_CACHE_MB,
    DEFAULT_PDF_AUTOFOCUS, DEFAULT_PDF_FULL_MODE, DEFAULT_PIN_ZOOM_BOUNCE_GATE,
    DEFAULT_PIN_ZOOM_BOUNCE_MS, DEFAULT_PIN_ZOOM_BOUNCE_POWER, DEFAULT_PIN_ZOOM_BOUNCE_SPEED_MS,
    DEFAULT_PREVIEW_SCALE_PERCENT, DEFAULT_Q_DIR_PREVIEWS, DEFAULT_REMEMBER_AUDIO_VOLUME,
    DEFAULT_REMEMBER_VIDEO_VOLUME, DEFAULT_RENDER_HTML, DEFAULT_RESPECT_AWAY_TIMER,
    DEFAULT_RUSTYFILES_PREVIEWS, DEFAULT_SAME_FILE_REHOVER_DELAY_MS, DEFAULT_SETTLING_DELAY_MS,
    DEFAULT_SILENT_AUTO_UPDATE, DEFAULT_SOLO_PIN_MODE, DEFAULT_SPINNER_DELAY_MS,
    DEFAULT_TEXT_DONT_PREVIEW_SECRETS, DEFAULT_TEXT_FONT_SCALE_PERCENT,
    DEFAULT_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS, DEFAULT_TEXT_SHOW_EXTENSIONLESS, DEFAULT_TICK_MS,
    DEFAULT_TOGGLE_KEY, DEFAULT_TTC_FACE, DEFAULT_UPDATE_CHECK_HOURS, DEFAULT_VIDEO_ENGINE,
    DEFAULT_VIDEO_ENGINE_FALLBACK, DEFAULT_VIDEO_HW_ACCEL, DEFAULT_VIDEO_SCALE_PERCENT,
    DEFAULT_VIDEO_SUBTITLES, DEFAULT_VIDEO_VOLUME, DEFAULT_WEBP_PLAYBACK_FPS,
    DEFAULT_WORDCRAFT_PATH, MAX_AFK_TIMER_SECS, MAX_ANIMATED_FPS_MAX, MAX_ANIMATED_WEBP_BUDGET_MB,
    MAX_AUDIO_MARK_OFFSET_Y, MAX_BEAT_HZ, MAX_DECODE_BUDGET_GB, MAX_DOCUMENT_CACHE_MB,
    MAX_ENGINE_GIVE_UP_SECS, MAX_GENERAL_DISK_CACHE_MB, MAX_HDR_EXPOSURE, MAX_IMAGE_CACHE_MB,
    MAX_IMAGE_DISK_CACHE_MB, MAX_OFFICE_ENGINE_IDLE_SECS, MAX_OTHERS_CACHE_MB,
    MAX_PIN_ZOOM_BOUNCE_MS, MAX_PIN_ZOOM_BOUNCE_POWER, MAX_PIN_ZOOM_BOUNCE_SPEED_MS,
    MAX_PREVIEW_SCALE_PERCENT, MAX_SPINNER_DELAY_MS, MAX_TEXT_FONT_SCALE_PERCENT,
    MAX_TEXT_SCROLL_FAR_EDGE_GRACE_PIXELS, MAX_TICK_MS, MAX_TTC_FACE, MAX_UPDATE_CHECK_HOURS,
    MAX_VOLUME, MAX_WEBP_PLAYBACK_FPS, MIN_ANIMATED_WEBP_BUDGET_MB, MIN_AUDIO_MARK_OFFSET_Y,
    MIN_BEAT_HZ, MIN_DECODE_BUDGET_GB, MIN_ENGINE_GIVE_UP_SECS, MIN_HDR_EXPOSURE,
    MIN_PIN_ZOOM_BOUNCE_POWER, MIN_PREVIEW_SCALE_PERCENT, MIN_TEXT_FONT_SCALE_PERCENT, MIN_TICK_MS,
    MIN_UPDATE_CHECK_HOURS, VIDEO_FFMPEG_ABOVE_PIXELS, VOLUME_CHOICES,
};
#[allow(unused_imports)]
pub use setting_types::{
    sanitize_dds_background, sanitize_hover_chrome_transparency, sanitize_html_background,
    sanitize_zoom_background, AudioSeek, AvoidMode, BeatHz, EngineIdle, HoverChromeBar,
    HoverInfoMode, InfoPanelMode, InfoPanelPosition, InfoPanelStyle, MarkdownMode, OfficeEngine,
    OfficeFallback, PinEndOfFile, PinInfoMode, PinMinimizeTo, PinNavFileTypes, PinOutOfFocus,
    PinScalingMode, PinShortcutsMode, PreviewMode, PreviewScale, PreviewType, TextTheme,
    ToggleKeyTarget, TransparentBackground, TriggerKeyMode, VideoEngine, DEFAULT_ANIMATED_SCALE,
    DEFAULT_AUDIO_LOOP, DEFAULT_AUDIO_SCALE, DEFAULT_AUDIO_SEEK, DEFAULT_AVOID_MODE,
    DEFAULT_BEAT_HZ, DEFAULT_BYPASS_PLACEMENT, DEFAULT_DDS_BACKGROUND, DEFAULT_DESIGN_BACKGROUND,
    DEFAULT_DESIGN_SCALE, DEFAULT_DOCUMENT_SCALE, DEFAULT_EBOOK_SCALE, DEFAULT_FOLLOW_CURSOR,
    DEFAULT_FONT_BACKGROUND, DEFAULT_FONT_SCALE, DEFAULT_HOVER_CHROME_BAR,
    DEFAULT_HOVER_CHROME_TRANSPARENCY, DEFAULT_HOVER_INFO_MODE,
    DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE, DEFAULT_HTML_BACKGROUND,
    DEFAULT_IMAGE_BACKGROUND, DEFAULT_INFO_PANEL_HORIZONTAL, DEFAULT_INFO_PANEL_POSITION,
    DEFAULT_INFO_PANEL_VERTICAL, DEFAULT_MODEL_SCALE, DEFAULT_PIN_ALWAYS_ON_TOP,
    DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW, DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU,
    DEFAULT_PIN_DOUBLE_CLICK_CENTER, DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE, DEFAULT_PIN_INFO_MODE,
    DEFAULT_PIN_MINIMIZE_TO, DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
    DEFAULT_PIN_MODE_AUDIO_END_OF_FILE, DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN,
    DEFAULT_PIN_MODE_AUDIO_SEEK, DEFAULT_PIN_MODE_AUDIO_SHUFFLE, DEFAULT_PIN_MODE_IMAGE_SHUFFLE,
    DEFAULT_PIN_MODE_VIDEO_END_OF_FILE, DEFAULT_PIN_MODE_VIDEO_SHUFFLE, DEFAULT_PIN_NAV_AUDIO,
    DEFAULT_PIN_NAV_IMAGE, DEFAULT_PIN_NAV_OTHERS, DEFAULT_PIN_NAV_VIDEO, DEFAULT_PIN_OPEN_KEY,
    DEFAULT_PIN_OUT_OF_FOCUS, DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP,
    DEFAULT_PIN_PAUSE_AUDIO, DEFAULT_PIN_PAUSE_VIDEO, DEFAULT_PIN_SCALING_MODE,
    DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY, DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE,
    DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP, DEFAULT_PIN_SHORTCUTS_MODE,
    DEFAULT_PIN_SHORTCUTS_PRIORITIZE, DEFAULT_PIN_UPDATE_ENABLED, DEFAULT_PIN_UPDATE_MOVE_TO_TOP,
    DEFAULT_PIN_UPDATE_ON_HOVER, DEFAULT_PREVIEW_MODE, DEFAULT_PREVIEW_SCALE, DEFAULT_TEXT_SCALE,
    DEFAULT_TOGGLE_KEY_TARGET, DEFAULT_TRIGGER_KEY_AFFECT_PIN_MODE, DEFAULT_VECTOR_BACKGROUND,
    DEFAULT_VECTOR_SCALE, DEFAULT_VIDEO_LOOP, DEFAULT_VIDEO_SCALE, DEFAULT_ZOOM_BACKGROUND,
};

// Test-only imports hoisted into this module so `mod tests` and its submodules get them through
// `use super::*`: `lists`, `Curve`, `Ini`, `CONFIG_SECTION` (`"settings"`), the `settings_io`
// helpers and `SETTING_GROUPS`, `fs`, `Duration`.
#[cfg(test)]
use crate::formats::lists;
#[cfg(test)]
use crate::readers::tone_map::Curve;
#[cfg(test)]
use configparser::ini::Ini;
#[cfg(test)]
use defaults::CONFIG_SECTION;
#[cfg(test)]
use settings_io::{headings_are_old, ordered_text, read_ini, take_reset_markers, SETTING_GROUPS};
#[cfg(test)]
use std::fs;
#[cfg(test)]
use std::time::Duration;

// Test-only guard from `settings_io`: points `AppConfig::config_path` at a per-test temp folder
// (also used by preview-window and tray tests), so no test reads or writes the machine's watched
// `config.ini`.
#[cfg(test)]
pub(crate) use settings_io::ConfigFolderOfItsOwn;

#[cfg(test)]
mod tests;
