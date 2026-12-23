//! The tray icon, and the menu it opens.
//!
//! This is the whole of what a user gets of this app by right-clicking one picture in Explorer:
//! an icon in the notification area, a menu of every setting this build has, and a handler per
//! row of it. It is also where the main thread spends the run (see `run_tray`), so the window
//! behind the icon is the app's own message loop rather than something it shares with a thread.
//!
//! It is split into five parts by what each one is asked for:
//!
//! - `ids` — the command id every row carries, and the table each menu lists. A click is
//!   answered by comparing against these, so a range that ran into another submenu's is a click
//!   read as the wrong setting.
//! - `submenus` — one builder per submenu, the words its items are written as, and the lookup
//!   that turns an id back into the choice it was listed for.
//! - `menus` — the popup itself, assembled from those builders in the order a user sees it.
//! - `commands` — what a click on a row does: one function per command, each writing one setting
//!   and telling whatever else reads it.
//! - `event_loop` — the window procedure behind the icon, and the loop that runs it.
//!
//! The order a change goes through is the order of that list: a menu is built from a table of
//! choices and a range of ids, a click names one of those ids, a handler turns it into a value
//! the setting holds, and the window procedure is what reads the click in the first place.

mod commands;
mod event_loop;
mod ids;
mod menus;
mod submenus;

pub(crate) use commands::toggle_by_the_toggle_key;
pub(crate) use commands::toggle_pin_always_on_top;
// What an engine install, and an update the app put on without asking, say back to the tray
// window: one `WM_APP`-style message onto the window that owns the loop it ends or settles (see
// `app::winget`, `app::updates`).
pub(crate) use event_loop::{
    leave_the_tray, note_install_awaited, note_install_finished, note_update_installed,
};
// The sizes the tray's `Text → Font Size` submenu offers, which is also what a `Ctrl` and a wheel over
// a pinned page step through: one list of sizes for the whole app rather than a copy per door (see
// `text_size_after_notches`).
pub use event_loop::run_tray;
pub(crate) use ids::FONT_SIZE_CHOICES;

// What the tests read through this module: the ids and tables each menu is built from, and the
// names the submenus and commands answer a click with.
#[cfg(test)]
#[allow(unused_imports)]
use crate::config::config::{
    AudioSeek, AvoidMode, EngineIdle, HoverChromeBar, HoverInfoMode, InfoPanelMode,
    InfoPanelPosition, InfoPanelStyle, PinInfoMode, PinMinimizeTo, PinOutOfFocus, PinScalingMode,
    PinShortcutsMode, PreviewMode, PreviewScale, ToggleKeyTarget, TransparentBackground,
    VideoEngine, DEFAULT_ANIMATED_SCALE, DEFAULT_AUDIO_SCALE, DEFAULT_AUDIO_SEEK,
    DEFAULT_AUDIO_VOLUME, DEFAULT_AVOID_MODE, DEFAULT_DDS_BACKGROUND, DEFAULT_DESIGN_BACKGROUND,
    DEFAULT_DOCUMENT_SCALE, DEFAULT_EBOOK_SCALE, DEFAULT_FONT_BACKGROUND, DEFAULT_FONT_SCALE,
    DEFAULT_HOVER_CHROME_BAR, DEFAULT_HOVER_CHROME_TRANSPARENCY, DEFAULT_HOVER_DELAY_MS,
    DEFAULT_HOVER_INFO_MODE, DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE, DEFAULT_HTML_BACKGROUND,
    DEFAULT_IMAGE_BACKGROUND, DEFAULT_INFO_PANEL_HORIZONTAL, DEFAULT_INFO_PANEL_POSITION,
    DEFAULT_INFO_PANEL_VERTICAL, DEFAULT_OTHERS_CACHE_MB, DEFAULT_PIN_INFO_MODE,
    DEFAULT_PIN_MINIMIZE_TO, DEFAULT_PIN_MODE_AUDIO_END_OF_FILE, DEFAULT_PIN_MODE_AUDIO_SEEK,
    DEFAULT_PIN_MODE_VIDEO_END_OF_FILE, DEFAULT_PIN_NAV_AUDIO, DEFAULT_PIN_NAV_IMAGE,
    DEFAULT_PIN_NAV_OTHERS, DEFAULT_PIN_NAV_VIDEO, DEFAULT_PIN_OUT_OF_FOCUS,
    DEFAULT_PIN_SCALING_MODE, DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY, DEFAULT_PIN_SHORTCUTS_MODE,
    DEFAULT_PREVIEW_SCALE, DEFAULT_RENDER_HTML, DEFAULT_RESPECT_AWAY_TIMER,
    DEFAULT_SAME_FILE_REHOVER_DELAY_MS, DEFAULT_SETTLING_DELAY_MS,
    DEFAULT_TRIGGER_KEY_AFFECT_PIN_MODE, DEFAULT_VECTOR_BACKGROUND, DEFAULT_VECTOR_SCALE,
    DEFAULT_VIDEO_ENGINE, DEFAULT_VIDEO_ENGINE_FALLBACK, DEFAULT_VIDEO_SCALE, DEFAULT_VIDEO_VOLUME,
    DEFAULT_ZOOM_BACKGROUND, MAX_DOCUMENT_CACHE_MB, MAX_GENERAL_DISK_CACHE_MB, MAX_IMAGE_CACHE_MB,
    MAX_IMAGE_DISK_CACHE_MB, MAX_OTHERS_CACHE_MB, VOLUME_CHOICES,
};
#[cfg(test)]
use commands::{audio_seek_at, avoid_mode_at, bitmap_scale_at, timing_delay_at};
#[cfg(test)]
use ids::{
    AFK_TIMER_CHOICES_SECS, AUDIO_SCALE_CHOICES, AUDIO_SEEK_CHOICES, AVOID_CHOICES,
    BACKGROUND_CHOICES, BITMAP_SCALE_CHOICES, CODEC_COMMANDS, DDS_BACKGROUND_CHOICES,
    DISK_CACHE_SIZE_CHOICES_MB, DOCUMENT_SCALE_CHOICES, ENGINE_IDLE_CHOICES,
    HTML_BACKGROUND_CHOICES, ID_TRAY_AFK_TIMER_BASE, ID_TRAY_ANIMATED_SCALE_BASE,
    ID_TRAY_AUDIO_LOOP, ID_TRAY_AUDIO_SCALE_BASE, ID_TRAY_AUDIO_SEEK_BASE, ID_TRAY_AUDIO_SHUFFLE,
    ID_TRAY_AUDIO_VOLUME_BASE, ID_TRAY_AVOID_BASE, ID_TRAY_CHECK_UPDATES, ID_TRAY_CODEC_BASE,
    ID_TRAY_DDS_BACKGROUND_BASE, ID_TRAY_DELAY_BASE, ID_TRAY_DESIGN_BACKGROUND_BASE,
    ID_TRAY_DESIGN_SCALE_BASE, ID_TRAY_DOCUMENT_CACHE_BASE, ID_TRAY_DOCUMENT_SCALE_BASE,
    ID_TRAY_EBOOK_SCALE_BASE, ID_TRAY_ENABLE, ID_TRAY_ENGINE_IDLE_BASE, ID_TRAY_ENGINE_OFFICE_MS,
    ID_TRAY_EXIT, ID_TRAY_F3D_IDLE_BASE, ID_TRAY_FONT_100, ID_TRAY_FONT_110,
    ID_TRAY_FONT_BACKGROUND_BASE, ID_TRAY_FONT_SCALE_BASE, ID_TRAY_GENERAL_DISK_CACHE_BASE,
    ID_TRAY_HOVER_CHROME_BAR, ID_TRAY_HOVER_CHROME_BAR_NONE, ID_TRAY_HOVER_CHROME_BAR_TRANSPARENT,
    ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED, ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE,
    ID_TRAY_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE, ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE,
    ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE, ID_TRAY_HOVER_INFO_STANDARD,
    ID_TRAY_HOVER_INFO_VERBOSE, ID_TRAY_HTML_BACKGROUND_BASE, ID_TRAY_IMAGE_BACKGROUND_BASE,
    ID_TRAY_IMAGE_CACHE_BASE, ID_TRAY_IMAGE_DISK_CACHE_BASE, ID_TRAY_IMAGE_SHUFFLE,
    ID_TRAY_INSTALL_BASE, ID_TRAY_MARKDOWN_RENDERED, ID_TRAY_MARKDOWN_SOURCE,
    ID_TRAY_MODEL_SCALE_BASE, ID_TRAY_MPV_BASE, ID_TRAY_MPV_IDLE_BASE,
    ID_TRAY_NORMALIZE_VIDEO_VOLUME, ID_TRAY_NORMALIZE_VOLUME, ID_TRAY_OPEN_CONFIG,
    ID_TRAY_OTHERS_CACHE_BASE, ID_TRAY_PIN_ALWAYS_ON_TOP,
    ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW, ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU,
    ID_TRAY_PIN_INFO_FILENAME_ONLY, ID_TRAY_PIN_INFO_STANDARD, ID_TRAY_PIN_INFO_VERBOSE,
    ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE,
    ID_TRAY_PIN_NAV_AUDIO_ALL, ID_TRAY_PIN_NAV_AUDIO_CATEGORY, ID_TRAY_PIN_NAV_IMAGE_ALL,
    ID_TRAY_PIN_NAV_IMAGE_CATEGORY, ID_TRAY_PIN_NAV_OTHERS_ALL, ID_TRAY_PIN_NAV_OTHERS_CATEGORY,
    ID_TRAY_PIN_NAV_VIDEO_ALL, ID_TRAY_PIN_NAV_VIDEO_CATEGORY,
    ID_TRAY_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP, ID_TRAY_PIN_OUT_OF_FOCUS_CLOSE,
    ID_TRAY_PIN_OUT_OF_FOCUS_NOTHING, ID_TRAY_PIN_PAUSE_AUDIO, ID_TRAY_PIN_PAUSE_VIDEO,
    ID_TRAY_PIN_RESTORE, ID_TRAY_PIN_SCALING_UNTIL_RESIZED, ID_TRAY_PIN_SCALING_USE_SETTINGS,
    ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY, ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE,
    ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP, ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY,
    ID_TRAY_PIN_SHORTCUTS_PRIORITIZE, ID_TRAY_PIN_UPDATE, ID_TRAY_PIN_UPDATE_HOVER,
    ID_TRAY_PIN_UPDATE_TOP, ID_TRAY_POSITION_BEST, ID_TRAY_POSITION_FOLLOW,
    ID_TRAY_PRIORITIZE_KEYBOARD, ID_TRAY_REHOVER_DELAY_BASE, ID_TRAY_REMEMBER_VIDEO_VOLUME,
    ID_TRAY_REMEMBER_VOLUME, ID_TRAY_RENDER_HTML, ID_TRAY_RESET_LISTS, ID_TRAY_RESET_SETTINGS,
    ID_TRAY_RESPECT_AWAY_TIMER, ID_TRAY_SCALE_BASE, ID_TRAY_SETTLING_DELAY_BASE,
    ID_TRAY_SILENT_AUTO_UPDATE, ID_TRAY_STARTUP, ID_TRAY_TEXT_DONT_PREVIEW_SECRETS,
    ID_TRAY_TEXT_SCALE_BASE, ID_TRAY_TEXT_SHOW_EXTENSIONLESS, ID_TRAY_THEME_CUSTOM_BASE,
    ID_TRAY_THEME_DARK, ID_TRAY_THEME_LIGHT, ID_TRAY_TICK_BASE, ID_TRAY_TRIGGER_AFFECT_PIN,
    ID_TRAY_TRIGGER_DISABLE, ID_TRAY_TRIGGER_ENABLE, ID_TRAY_TRIGGER_ENABLED,
    ID_TRAY_TYPE_ARCHIVES, ID_TRAY_TYPE_AUDIO, ID_TRAY_TYPE_DESIGN, ID_TRAY_TYPE_DOCUMENT,
    ID_TRAY_TYPE_EBOOK, ID_TRAY_TYPE_FONTS, ID_TRAY_TYPE_IMAGES, ID_TRAY_TYPE_MODELS,
    ID_TRAY_TYPE_TEXT, ID_TRAY_TYPE_VECTOR, ID_TRAY_TYPE_VIDEOS, ID_TRAY_UPDATE,
    ID_TRAY_VECTOR_BACKGROUND_BASE, ID_TRAY_VECTOR_SCALE_BASE, ID_TRAY_VIDEO_ENGINE_BASE,
    ID_TRAY_VIDEO_ENGINE_FALLBACK, ID_TRAY_VIDEO_HW_ACCEL, ID_TRAY_VIDEO_LOOP,
    ID_TRAY_VIDEO_SCALE_BASE, ID_TRAY_VIDEO_SHUFFLE, ID_TRAY_VIDEO_SUBTITLES,
    ID_TRAY_VIDEO_VOLUME_BASE, ID_TRAY_WEBVIEW_IDLE_BASE, ID_TRAY_ZOOM_BACKGROUND_BASE,
    IMAGE_CACHE_SIZE_CHOICES_MB, INSTALL_COMMANDS, MPV_COMMANDS, OTHERS_CACHE_SIZE_CHOICES_MB,
    PIN_END_OF_FILE_CHOICES, TICK_CHOICES_MS, TIMING_DELAY_CHOICES_MS, VIDEO_ENGINE_CHOICES,
    ZOOM_BACKGROUND_CHOICES,
};
#[cfg(test)]
use submenus::{
    audio_scale_at, audio_seek_label, avoid_label, background_at, background_label,
    bitmap_scale_label, cache_size_label, dds_background_at, document_scale_at,
    document_scale_label, enable_preview_label, end_of_file_label, engine_idle_at,
    engine_idle_label, hover_chrome_bar_label, hover_info_mode_label, html_background_at,
    info_panel_mode_at, info_panel_mode_label, info_panel_position_at, info_panel_position_label,
    install_row, pin_info_mode_label, pin_key_label, pin_minimize_label, pin_mode_audio_seek_label,
    pin_nav_label, pin_only_mode_label, pin_out_of_focus_label, pin_scaling_label,
    pin_shortcuts_explorer_only_label, pin_shortcuts_global_mode_label,
    pin_shortcuts_in_focus_only_label, pin_shortcuts_menu_label, pin_shortcuts_mode_label,
    pin_update_label, preview_mode_label, remember_volume_label, system_menu_label,
    timing_delay_menu, toggle_key_menu_label, toggle_key_target_label, update_available_label,
    video_engine_label, video_path_items, zoom_background_at, MF_RADIOCHECK,
};

#[cfg(test)]
mod tests;
