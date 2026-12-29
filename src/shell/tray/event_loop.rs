//! The tray window: the message proc behind the icon, and the loop that runs it.
//!
//! One window and one function carry every message the tray gets, which is why the whole
//! match runs under `catch_unwind`: it is `extern "system"`, so a panic unwinding out of it
//! cannot unwind and takes the process with it. One bad menu build would otherwise be a dead
//! app rather than a tray that did not open. The catch is as wide as the proc on purpose,
//! because the menu build, the handlers and the arm that re-adds the icon after Explorer
//! restarts are one code path to a user - and it is safe only because nothing in this codebase
//! takes a poisoned lock fatally (see `tray_window_proc`).
//!
//! `run_tray` is the main thread's run: it registers the class, makes the window, adds the
//! icon, and pumps messages until the window is destroyed.

use super::commands::{
    browse_artcraft_engine_path, browse_ffmpeg_path, browse_mpv_path, browse_office_engine_path,
    merge_language_file, open_config_file, open_language_folder, reset_lists_from_tray,
    reset_settings_from_tray, restore_pin_mode, set_afk_timer, set_animated_scale,
    set_animated_webp_budget_mb, set_artcraft_engine_path, set_audio_scale, set_audio_seek,
    set_audio_volume, set_avoid_mode, set_dds_background, set_decode_budget_gb,
    set_design_background, set_design_scale, set_document_cache_mb, set_document_scale,
    set_ebook_scale, set_f3d_idle, set_ffmpeg_path, set_follow_cursor, set_font_background,
    set_font_scale, set_general_disk_cache_mb, set_hover_chrome_bar, set_hover_delay,
    set_hover_info_mode, set_hover_info_panel_mode, set_hover_info_panel_position,
    set_html_background, set_image_background, set_image_cache_mb, set_image_disk_cache_mb,
    set_language_from_menu, set_language_system, set_markdown_mode, set_model_scale,
    set_mpv_engine_idle, set_mpv_path, set_office_engine, set_office_engine_idle,
    set_office_engine_path, set_office_fallback, set_others_cache_mb, set_pin_end_of_file,
    set_pin_info_mode, set_pin_minimize_to, set_pin_mode_audio_seek, set_pin_nav_audio,
    set_pin_nav_image, set_pin_nav_others, set_pin_nav_video, set_pin_out_of_focus,
    set_pin_scaling_mode, set_pin_shortcuts_explorer_only, set_pin_shortcuts_global_mode,
    set_pin_shortcuts_in_focus_only, set_preview_mode, set_preview_scale,
    set_same_file_rehover_delay, set_settling_delay, set_text_font_scale, set_text_scale,
    set_theme, set_theme_from_menu, set_tick_ms, set_toggle_key_target, set_trigger_key_mode,
    set_vector_background, set_vector_scale, set_video_engine, set_video_scale, set_video_volume,
    set_webview_idle, set_webview_pdf_idle, set_zoom_background, toggle_arke_previews,
    toggle_browse_dialog_preview, toggle_by_the_toggle_key, toggle_bypass_placement,
    toggle_check_for_updates, toggle_custom_preview_enabled, toggle_elevate_hand_offs,
    toggle_everything_previews, toggle_gpui_app_previews,
    toggle_hover_info_panel_persist_in_pin_mode, toggle_loop, toggle_metadata,
    toggle_normalize_video_volume, toggle_normalize_volume, toggle_pdf_autofocus,
    toggle_pdf_full_mode, toggle_pin_always_on_top,
    toggle_pin_always_on_top_affect_detached_window, toggle_pin_camera_follows,
    toggle_pin_ctrl_right_click_menu, toggle_pin_out_of_focus_affect_always_on_top,
    toggle_pin_pause_audio, toggle_pin_pause_video, toggle_pin_playlist_always_open,
    toggle_pin_shortcuts_global_mode_affect_always_on_top, toggle_pin_shortcuts_prioritize,
    toggle_pin_shuffle, toggle_pin_update_enabled, toggle_pin_update_move_to_top,
    toggle_pin_update_on_hover, toggle_preview_type, toggle_prioritize_keyboard,
    toggle_q_dir_previews, toggle_remember_audio_volume, toggle_remember_video_volume,
    toggle_render_html, toggle_respect_away_timer, toggle_run_as_administrator,
    toggle_rustyfiles_previews, toggle_silent_auto_update, toggle_solo_pin_mode, toggle_startup,
    toggle_text_dont_preview_secrets, toggle_text_show_extensionless,
    toggle_trigger_key_affect_pin_mode, toggle_trigger_key_enabled, toggle_video_engine_fallback,
    toggle_video_hw_accel, toggle_video_subtitles, use_builtin_language, MetadataFamily,
    PinShuffle,
};
use super::ids::{
    AFK_TIMER_CHOICES_SECS, ANIMATED_WEBP_BUDGET_CHOICES_MB, ART_CRAFT_ENGINES,
    AUDIO_SCALE_CHOICES, AUDIO_SEEK_CHOICES, AVOID_CHOICES, BACKGROUND_CHOICES,
    BITMAP_SCALE_CHOICES, CODEC_COMMANDS, DDS_BACKGROUND_CHOICES, DECODE_BUDGET_CHOICES_GB,
    DISK_CACHE_SIZE_CHOICES_MB, DOCUMENT_SCALE_CHOICES, DUE_TICK_MS, ENGINE_IDLE_CHOICES,
    FFMPEG_COMMANDS, HTML_BACKGROUND_CHOICES, ID_TRAY_AFK_TIMER_BASE, ID_TRAY_ANIMATED_SCALE_BASE,
    ID_TRAY_ANIMATED_WEBP_BUDGET_BASE, ID_TRAY_ARKE_PREVIEWS, ID_TRAY_ARTCRAFT_ENABLED,
    ID_TRAY_ARTCRAFT_PATH_BASE, ID_TRAY_AUDIO_LOOP, ID_TRAY_AUDIO_SCALE_BASE,
    ID_TRAY_AUDIO_SEEK_BASE, ID_TRAY_AUDIO_SHUFFLE, ID_TRAY_AUDIO_VOLUME_BASE, ID_TRAY_AVOID_BASE,
    ID_TRAY_BROWSE_DIALOG_PREVIEW_ENABLED, ID_TRAY_BYPASS_PLACEMENT, ID_TRAY_CHECK_UPDATES,
    ID_TRAY_CODEC_BASE, ID_TRAY_CUSTOM_PREVIEW_EDIT, ID_TRAY_CUSTOM_PREVIEW_ENABLE,
    ID_TRAY_DDS_BACKGROUND_BASE, ID_TRAY_DECODE_BUDGET_BASE, ID_TRAY_DELAY_BASE,
    ID_TRAY_DESIGN_BACKGROUND_BASE, ID_TRAY_DESIGN_SCALE_BASE, ID_TRAY_DOCUMENT_CACHE_BASE,
    ID_TRAY_DOCUMENT_SCALE_BASE, ID_TRAY_EBOOK_SCALE_BASE, ID_TRAY_ELEVATE_HAND_OFFS,
    ID_TRAY_ENABLE, ID_TRAY_ENGINE_IDLE_BASE, ID_TRAY_ENGINE_OFFICE_MS,
    ID_TRAY_EVERYTHING_PREVIEWS, ID_TRAY_EXIT, ID_TRAY_F3D_IDLE_BASE, ID_TRAY_FFMPEG_PATH_BASE,
    ID_TRAY_FONT_100, ID_TRAY_FONT_110, ID_TRAY_FONT_125, ID_TRAY_FONT_150, ID_TRAY_FONT_175,
    ID_TRAY_FONT_200, ID_TRAY_FONT_250, ID_TRAY_FONT_300, ID_TRAY_FONT_400, ID_TRAY_FONT_70,
    ID_TRAY_FONT_80, ID_TRAY_FONT_90, ID_TRAY_FONT_BACKGROUND_BASE, ID_TRAY_FONT_SCALE_BASE,
    ID_TRAY_GENERAL_DISK_CACHE_BASE, ID_TRAY_GPUI_APP_PREVIEWS, ID_TRAY_HOVER_CHROME_BAR,
    ID_TRAY_HOVER_CHROME_BAR_NONE, ID_TRAY_HOVER_CHROME_BAR_TRANSPARENT,
    ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED, ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE,
    ID_TRAY_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE, ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE,
    ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE, ID_TRAY_HOVER_INFO_STANDARD,
    ID_TRAY_HOVER_INFO_VERBOSE, ID_TRAY_HTML_BACKGROUND_BASE, ID_TRAY_IMAGE_BACKGROUND_BASE,
    ID_TRAY_IMAGE_CACHE_BASE, ID_TRAY_IMAGE_DISK_CACHE_BASE, ID_TRAY_IMAGE_SHUFFLE,
    ID_TRAY_INSTALL_BASE, ID_TRAY_LANGUAGE_BASE, ID_TRAY_LANGUAGE_MERGE,
    ID_TRAY_LANGUAGE_OPEN_FOLDER, ID_TRAY_LANGUAGE_SYSTEM, ID_TRAY_LANGUAGE_USE_BUILTIN,
    ID_TRAY_MARKDOWN_RENDERED, ID_TRAY_MARKDOWN_SOURCE, ID_TRAY_METADATA_C2PA,
    ID_TRAY_METADATA_EXIF, ID_TRAY_METADATA_ICC, ID_TRAY_METADATA_IPTC,
    ID_TRAY_METADATA_MAKER_NOTES, ID_TRAY_METADATA_XMP, ID_TRAY_MODEL_SCALE_BASE, ID_TRAY_MPV_BASE,
    ID_TRAY_MPV_IDLE_BASE, ID_TRAY_NORMALIZE_VIDEO_VOLUME, ID_TRAY_NORMALIZE_VOLUME,
    ID_TRAY_OFFICE_FALLBACK_BASE, ID_TRAY_OFFICE_PATH_BASE, ID_TRAY_OPEN_CONFIG,
    ID_TRAY_OTHERS_CACHE_BASE, ID_TRAY_PDF_AUTOFOCUS, ID_TRAY_PDF_FULL_MODE,
    ID_TRAY_PIN_ALWAYS_ON_TOP, ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW,
    ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU, ID_TRAY_PIN_INFO_FILENAME_ONLY, ID_TRAY_PIN_INFO_STANDARD,
    ID_TRAY_PIN_INFO_VERBOSE, ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_MINIMIZE_TASKBAR,
    ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS, ID_TRAY_PIN_MODE_AUDIO_END_OF_FILE_BASE,
    ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN, ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE,
    ID_TRAY_PIN_MODE_VIDEO_END_OF_FILE_BASE, ID_TRAY_PIN_NAV_AUDIO_ALL,
    ID_TRAY_PIN_NAV_AUDIO_CATEGORY, ID_TRAY_PIN_NAV_IMAGE_ALL, ID_TRAY_PIN_NAV_IMAGE_CATEGORY,
    ID_TRAY_PIN_NAV_OTHERS_ALL, ID_TRAY_PIN_NAV_OTHERS_CATEGORY, ID_TRAY_PIN_NAV_VIDEO_ALL,
    ID_TRAY_PIN_NAV_VIDEO_CATEGORY, ID_TRAY_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP,
    ID_TRAY_PIN_OUT_OF_FOCUS_CLOSE, ID_TRAY_PIN_OUT_OF_FOCUS_NOTHING, ID_TRAY_PIN_PAUSE_AUDIO,
    ID_TRAY_PIN_PAUSE_VIDEO, ID_TRAY_PIN_RESTORE, ID_TRAY_PIN_SCALING_UNTIL_RESIZED,
    ID_TRAY_PIN_SCALING_USE_SETTINGS, ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY,
    ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE, ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP,
    ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY, ID_TRAY_PIN_SHORTCUTS_PRIORITIZE, ID_TRAY_PIN_UPDATE,
    ID_TRAY_PIN_UPDATE_HOVER, ID_TRAY_PIN_UPDATE_TOP, ID_TRAY_POSITION_BEST,
    ID_TRAY_POSITION_FOLLOW, ID_TRAY_PREVIEW_MODE_BOTH, ID_TRAY_PREVIEW_MODE_HOVER,
    ID_TRAY_PREVIEW_MODE_PIN, ID_TRAY_PREVIEW_MODE_PROMOTION, ID_TRAY_PRIORITIZE_KEYBOARD,
    ID_TRAY_Q_DIR_PREVIEWS, ID_TRAY_REHOVER_DELAY_BASE, ID_TRAY_REMEMBER_VIDEO_VOLUME,
    ID_TRAY_REMEMBER_VOLUME, ID_TRAY_RENDER_HTML, ID_TRAY_RESET_LISTS, ID_TRAY_RESET_SETTINGS,
    ID_TRAY_RESPECT_AWAY_TIMER, ID_TRAY_RUN_AS_ADMINISTRATOR, ID_TRAY_RUSTYFILES_PREVIEWS,
    ID_TRAY_SCALE_BASE, ID_TRAY_SETTLING_DELAY_BASE, ID_TRAY_SILENT_AUTO_UPDATE,
    ID_TRAY_SOLO_PIN_MODE, ID_TRAY_STARTUP, ID_TRAY_TEXT_DONT_PREVIEW_SECRETS,
    ID_TRAY_TEXT_SCALE_BASE, ID_TRAY_TEXT_SHOW_EXTENSIONLESS, ID_TRAY_THEME_CUSTOM_BASE,
    ID_TRAY_THEME_DARK, ID_TRAY_THEME_LIGHT, ID_TRAY_TICK_BASE, ID_TRAY_TOGGLE_KEY_BOTH,
    ID_TRAY_TOGGLE_KEY_HOVER, ID_TRAY_TOGGLE_KEY_PIN, ID_TRAY_TRIGGER_AFFECT_PIN,
    ID_TRAY_TRIGGER_DISABLE, ID_TRAY_TRIGGER_ENABLE, ID_TRAY_TRIGGER_ENABLED,
    ID_TRAY_TYPE_ARCHIVES, ID_TRAY_TYPE_AUDIO, ID_TRAY_TYPE_DESIGN, ID_TRAY_TYPE_DOCUMENT,
    ID_TRAY_TYPE_EBOOK, ID_TRAY_TYPE_FONTS, ID_TRAY_TYPE_IMAGES, ID_TRAY_TYPE_MODELS,
    ID_TRAY_TYPE_TEXT, ID_TRAY_TYPE_VECTOR, ID_TRAY_TYPE_VIDEOS, ID_TRAY_UPDATE,
    ID_TRAY_VECTOR_BACKGROUND_BASE, ID_TRAY_VECTOR_SCALE_BASE, ID_TRAY_VIDEO_ENGINE_BASE,
    ID_TRAY_VIDEO_ENGINE_FALLBACK, ID_TRAY_VIDEO_HW_ACCEL, ID_TRAY_VIDEO_LOOP,
    ID_TRAY_VIDEO_SCALE_BASE, ID_TRAY_VIDEO_SHUFFLE, ID_TRAY_VIDEO_SUBTITLES,
    ID_TRAY_VIDEO_VOLUME_BASE, ID_TRAY_WEBVIEW_IDLE_BASE, ID_TRAY_WEBVIEW_PDF_IDLE_BASE,
    ID_TRAY_ZOOM_BACKGROUND_BASE, IMAGE_CACHE_SIZE_CHOICES_MB, INSTALL_COMMANDS,
    MAX_TRAY_CUSTOM_THEMES, MAX_TRAY_LANGUAGES, MPV_COMMANDS, OFFICE_FALLBACK_CHOICES,
    OFFICE_PATH_ENGINES, OFFICE_PATH_ITEMS, OTHERS_CACHE_SIZE_CHOICES_MB, PIN_END_OF_FILE_CHOICES,
    TASKBAR_CREATED, TICK_CHOICES_MS, TIMER_CHECK, TIMER_DUE, TIMING_DELAY_CHOICES_MS, TRAY_CLASS,
    TRAY_HWND, VIDEO_ENGINE_CHOICES, WM_TRAYICON, WM_TRAY_INSTALL_AWAITING,
    WM_TRAY_INSTALL_FINISHED, WM_TRAY_LEAVE, WM_TRAY_UPDATE_INSTALLED, ZOOM_BACKGROUND_CHOICES,
};
use super::menus::show_context_menu;
use super::submenus::{
    info_panel_mode_at, info_panel_position_at, install_engine, open_codec_page,
    video_path_row_offset,
};

use crate::app::{dialogs, updates, winget};
use crate::config::config::{
    HoverChromeBar, HoverInfoMode, InfoPanelMode, InfoPanelPosition, MarkdownMode, OfficeEngine,
    PinInfoMode, PinMinimizeTo, PinNavFileTypes, PinOutOfFocus, PinScalingMode, PreviewMode,
    PreviewType, TextTheme, ToggleKeyTarget, TriggerKeyMode, VOLUME_CHOICES,
};
use crate::shell::explorer_hook;
use crate::{StartupTrace, RUNNING};
use std::panic::catch_unwind;
use std::sync::atomic::Ordering;
use std::time::{Duration, Instant};
use windows::core::w;
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::Shell::{
    Shell_NotifyIconW, NIF_ICON, NIF_MESSAGE, NIF_TIP, NIM_ADD, NIM_DELETE, NOTIFYICONDATAW,
};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DispatchMessageW, GetMessageW, KillTimer, PostMessageW,
    PostQuitMessage, RegisterClassExW, RegisterWindowMessageW, SetTimer, TranslateMessage,
    CS_HREDRAW, CS_VREDRAW, MSG, PBT_APMRESUMEAUTOMATIC, PBT_APMRESUMESUSPEND, SPI_SETWORKAREA,
    WM_COMMAND, WM_DESTROY, WM_DISPLAYCHANGE, WM_DPICHANGED, WM_LBUTTONUP, WM_POWERBROADCAST,
    WM_RBUTTONUP, WM_SETTINGCHANGE, WM_TIMER, WNDCLASSEXW, WS_EX_TOOLWINDOW, WS_POPUP,
};

/// The one function every message the tray window gets arrives in. It is `extern "system"`,
/// which means a panic unwinding out of it cannot unwind: the ABI boundary aborts the process
/// instead, so one bad menu build is a dead app rather than a tray that did not open. The whole
/// match is therefore run under `catch_unwind`, and a panic returns `LRESULT(0)` and leaves the
/// app running.
///
/// The catch is deliberately as wide as the whole proc, because the tray is one window and one
/// function: the menu build, the `WM_COMMAND` handlers that write a setting, and the arm that
/// re-adds the icon after Explorer restarts are all the same code path to a user, and one guard
/// there covers all three.
///
/// That width is safe because nothing in this codebase takes a poisoned lock fatally —
/// repo-wide there is not one `lock().unwrap()` call. `CONFIG`, `TRAY_CUSTOM_THEMES` and the
/// update caches are all read through `if let Ok` or `.map(..).unwrap_or(..)`, so a panic partway
/// through a build leaves the menu to open with defaults rather than failing the same way twice.
/// Keep that invariant: the day someone adds a `lock().unwrap()`, this catch stops being a
/// safety net and starts being a wedge generator.
///
/// The one ugly consequence, stated plainly: a panic in a `WM_COMMAND` handler unwinds out of
/// the message pump inside `TrackPopupMenu`, so `TrackPopupMenu` never returns to the code that
/// called it, `DestroyMenu` after it is skipped, and the menu is left on screen attached to a
/// leaked handle. It still works, and it goes away when the user dismisses it, but it does not
/// go away on its own. That is a better outcome than a dead process; it is not a clean one.
unsafe extern "system" fn tray_window_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    catch_unwind(|| {
        let taskbar_created = TASKBAR_CREATED.load(Ordering::Acquire);
        match msg {
            _ if taskbar_created != 0 && msg == taskbar_created => {
                // Explorer (taskbar) restarted; re-add tray icon
                remove_tray_icon(hwnd);
                let _ = add_tray_icon(hwnd);
                // The Shell objects the Explorer hook resolves items through are served
                // by explorer.exe, so the ones it holds are proxies into the process
                // that is gone: it has to build them again, or nothing resolves until
                // the app itself is restarted.
                explorer_hook::note_explorer_restart();
                LRESULT(0)
            }
            WM_TRAYICON => {
                let event = lparam.0 as u32;
                // While one of the app's dialogs is on screen the tray answers nothing: a menu
                // opened over it would be a second way into the same question, and a dialog —
                // which owns no window of this app's — is not modal to anything.
                if (event == WM_RBUTTONUP || event == WM_LBUTTONUP) && !dialogs::is_confirming() {
                    show_context_menu(hwnd);
                }
                LRESULT(0)
            }
            // An install the `Components → Install` rows started has finished. The worker has already
            // re-probed the machine and recorded what it installed, so what is left is the slot
            // that kept a second install from starting — and the menu is built when it is opened,
            // so the next opening is the one that lists the new answer.
            // The app is ending itself for a copy that is already starting — the hand-over an
            // elevated start makes (see `commands::toggles::elevate_the_startup_write`). It is
            // posted rather than stored where the click happened because `PostQuitMessage`
            // reaches only the calling thread's own queue, and the message loop is this one's.
            WM_TRAY_LEAVE => {
                RUNNING.store(false, Ordering::SeqCst);
                PostQuitMessage(0);
                LRESULT(0)
            }
            WM_TRAY_INSTALL_FINISHED => {
                winget::settle();
                LRESULT(0)
            }
            WM_TRAY_INSTALL_AWAITING => {
                if updates::awaiting_install() {
                    let _ = SetTimer(hwnd, TIMER_DUE, DUE_TICK_MS, None);
                }
                LRESULT(0)
            }
            // An update a check found has been put on without asking: the installer is running and
            // this app has to be gone before it can replace it, so what is left is the same ending
            // `Exit` and the `Auto` answer are. It is not a start-only thing: any check installs what
            // it finds while `updates::the_app_is_idle` holds, and the one that found it over a pin
            // is owed until the tray's short tick takes it.
            WM_TRAY_UPDATE_INSTALLED => {
                RUNNING.store(false, Ordering::SeqCst);
                PostQuitMessage(0);
                LRESULT(0)
            }
            // A timer of the tray's own has come round. The hours one asks for a check, which runs
            // on a thread of its own as every check does; the short one takes an install the checks
            // are owed, which is the only road it has once the user has finished what they were
            // doing. The check timer is re-armed from the file each time it fires, so a
            // `update_check_hours` written since the last one is honoured on the spot — a `SetTimer`
            // with the same id replaces the period rather than adding a second timer.
            WM_TIMER => {
                match wparam.0 {
                    TIMER_CHECK => {
                        let _ = SetTimer(hwnd, TIMER_CHECK, updates::check_interval_ms(), None);
                        updates::request_check();
                    }
                    TIMER_DUE => {
                        updates::settle_the_owed_install();
                        if !updates::awaiting_install() {
                            let _ = KillTimer(hwnd, TIMER_DUE);
                        }
                    }
                    _ => {}
                }
                LRESULT(0)
            }
            WM_COMMAND => {
                let cmd = (wparam.0 & 0xFFFF) as u16;
                match cmd {
                    ID_TRAY_EXIT => {
                        RUNNING.store(false, Ordering::SeqCst);
                        PostQuitMessage(0);
                    }
                    ID_TRAY_STARTUP => {
                        toggle_startup();
                    }
                    // The two rows under it: whether the logon that starts this app starts it
                    // elevated, and whether an elevated run hands a program it starts its own
                    // token. The first is the one row of the tray that can raise a UAC prompt,
                    // because what it writes is a scheduled task and a task is the machine's.
                    ID_TRAY_RUN_AS_ADMINISTRATOR => {
                        toggle_run_as_administrator();
                    }
                    ID_TRAY_ELEVATE_HAND_OFFS => {
                        toggle_elevate_hand_offs();
                    }
                    ID_TRAY_UPDATE => {
                        // The update row answers three ways, and only one of them ends this app:
                        // `Auto` is the installer, which runs silently, replaces this app and
                        // starts it again, so the app ends itself here rather than waiting to be
                        // terminated by the installer it just started; `Manual` is the release
                        // page opened in the user's own browser; `Cancel` is a click that does
                        // nothing and a menu that stays as it was.
                        match updates::ask() {
                            updates::Answer::Auto => {
                                // A run with an installer ends itself for it to replace the exe;
                                // a portable run's answer is the release page, which `install`
                                // opens itself, and nothing here ends.
                                let installed = updates::install();
                                if installed && !crate::paths::portable() {
                                    RUNNING.store(false, Ordering::SeqCst);
                                    PostQuitMessage(0);
                                }
                            }
                            updates::Answer::Manual => updates::open_release_page(),
                            updates::Answer::Cancel => {}
                        }
                    }
                    // The `System → Check for Updates` switch: whether the app asks
                    // GitHub for a newer release on its own. What a check finds is
                    // offered on the row above this menu's `System` submenu, and
                    // nowhere at all where there is nothing to put on.
                    ID_TRAY_CHECK_UPDATES => {
                        toggle_check_for_updates();
                    }
                    // The `System → Silent Auto-Update` switch, under the one above it: whether
                    // an update any check finds is put on without asking, wherever the app is idle.
                    // Turning it on while one is already on offer puts that one on, on a thread of
                    // its own — the download is megabytes and this is the menu's own thread — or
                    // keeps it owed where a pin or a menu is on screen (see `the_app_is_idle`).
                    ID_TRAY_SILENT_AUTO_UPDATE => {
                        toggle_silent_auto_update();
                    }
                    // The tray's Enable Preview row throws the same switch as the toggle key:
                    // the gate(s) the mode and target name (see `toggle_by_the_toggle_key`).
                    ID_TRAY_ENABLE => {
                        toggle_by_the_toggle_key();
                    }
                    // The `Preview Mode` submenu's four answers: what this run shows at all,
                    // the gate in front of the toggle key's two gates (see `set_preview_mode`).
                    ID_TRAY_PREVIEW_MODE_BOTH => set_preview_mode(PreviewMode::Both),
                    ID_TRAY_PREVIEW_MODE_PROMOTION => set_preview_mode(PreviewMode::HoverPromotion),
                    ID_TRAY_PREVIEW_MODE_HOVER => set_preview_mode(PreviewMode::HoverOnly),
                    ID_TRAY_PREVIEW_MODE_PIN => set_preview_mode(PreviewMode::PinOnly),
                    // And what the toggle key turns on and off under the mode, in the `Toggle Key`
                    // submenu below the trigger key's (see `set_toggle_key_target`).
                    ID_TRAY_TOGGLE_KEY_BOTH => set_toggle_key_target(ToggleKeyTarget::Both),
                    ID_TRAY_TOGGLE_KEY_HOVER => set_toggle_key_target(ToggleKeyTarget::HoverOnly),
                    ID_TRAY_TOGGLE_KEY_PIN => set_toggle_key_target(ToggleKeyTarget::PinOnly),
                    // The `Preview Settings → General → Enable in Browse Dialogs` row: whether a preview is
                    // made where a browse dialog is showing. It writes no window of its own and takes none
                    // down of a folder's — a dialog is nobody's Explorer window — and the preview on screen
                    // is rebuilt from the hover it came from, so a preview standing in a dialog goes with
                    // the switch that stopped it (see `toggle_browse_dialog_preview`).
                    ID_TRAY_BROWSE_DIALOG_PREVIEW_ENABLED => {
                        toggle_browse_dialog_preview();
                    }
                    // The other row of the same `General` submenu: whether a preview is made where
                    // Everything is showing its results. It writes no window of its own — Everything's
                    // window is somebody else's, and nothing here moves it — and the preview on screen is
                    // rebuilt from the hover it came from, so one standing in Everything goes with the
                    // switch that stopped it (see `toggle_everything_previews`).
                    ID_TRAY_EVERYTHING_PREVIEWS => {
                        toggle_everything_previews();
                    }
                    // And of the fourth kind: whether a preview is made in a Q-Dir pane. Q-Dir's
                    // windows are somebody else's and nothing here moves them, so what the switch
                    // stops is the preview standing in one (see `toggle_q_dir_previews`).
                    ID_TRAY_Q_DIR_PREVIEWS => {
                        toggle_q_dir_previews();
                    }
                    // And the two GPU-drawn file managers beside it, in the same `General` submenu:
                    // rustyfiles (a stock GPUI window class and the `rustyfiles.exe` process behind it)
                    // and Arke (its own `ArkeWindow` class). Both are on where the app starts (see
                    // `toggle_rustyfiles_previews` and `toggle_arke_previews`).
                    ID_TRAY_RUSTYFILES_PREVIEWS => {
                        toggle_rustyfiles_previews();
                    }
                    ID_TRAY_ARKE_PREVIEWS => {
                        toggle_arke_previews();
                    }
                    // Below the separator: the generic GPUI switch, off where the app starts, for any
                    // other GPUI program whose rows and path bar the generic reader can read (see
                    // `toggle_gpui_app_previews`).
                    ID_TRAY_GPUI_APP_PREVIEWS => {
                        toggle_gpui_app_previews();
                    }
                    // The `Restore Pin Mode Window` row above `System`: a command rather than a
                    // switch, and one that writes nothing — the pin that is up is put back over
                    // everything and given the keyboard (see `restore_pin_mode`).
                    ID_TRAY_PIN_RESTORE => {
                        restore_pin_mode();
                    }
                    ID_TRAY_PIN_ALWAYS_ON_TOP => {
                        toggle_pin_always_on_top();
                    }
                    ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW => {
                        toggle_pin_always_on_top_affect_detached_window();
                    }
                    ID_TRAY_PIN_UPDATE => {
                        toggle_pin_update_enabled();
                    }
                    ID_TRAY_PIN_UPDATE_HOVER => {
                        toggle_pin_update_on_hover();
                    }
                    ID_TRAY_PIN_UPDATE_TOP => {
                        toggle_pin_update_move_to_top();
                    }
                    ID_TRAY_PIN_PAUSE_AUDIO => {
                        toggle_pin_pause_audio();
                    }
                    ID_TRAY_PIN_PAUSE_VIDEO => {
                        toggle_pin_pause_video();
                    }
                    ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU => {
                        toggle_pin_ctrl_right_click_menu();
                    }
                    ID_TRAY_PIN_INFO_FILENAME_ONLY => set_pin_info_mode(PinInfoMode::FilenameOnly),
                    ID_TRAY_PIN_INFO_STANDARD => set_pin_info_mode(PinInfoMode::Standard),
                    ID_TRAY_PIN_INFO_VERBOSE => set_pin_info_mode(PinInfoMode::Verbose),
                    ID_TRAY_HOVER_INFO_STANDARD => set_hover_info_mode(HoverInfoMode::Standard),
                    ID_TRAY_HOVER_INFO_VERBOSE => set_hover_info_mode(HoverInfoMode::Verbose),
                    ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED => {
                        set_hover_info_mode(HoverInfoMode::ExtremelyDetailed)
                    }
                    ID_TRAY_HOVER_CHROME_BAR => set_hover_chrome_bar(HoverChromeBar::ChromeBar),
                    ID_TRAY_HOVER_CHROME_BAR_TRANSPARENT => {
                        set_hover_chrome_bar(HoverChromeBar::ChromeBarTransparent)
                    }
                    ID_TRAY_HOVER_CHROME_BAR_NONE => set_hover_chrome_bar(HoverChromeBar::None),
                    ID_TRAY_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE => {
                        toggle_hover_info_panel_persist_in_pin_mode()
                    }
                    cmd if (ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE
                        ..ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE
                            + InfoPanelPosition::ALL.len() as u16)
                        .contains(&cmd) =>
                    {
                        if let Some(position) =
                            info_panel_position_at(cmd - ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE)
                        {
                            set_hover_info_panel_position(position);
                        }
                    }
                    cmd if (ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE
                        ..ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE
                            + InfoPanelMode::ALL.len() as u16)
                        .contains(&cmd) =>
                    {
                        if let Some(mode) =
                            info_panel_mode_at(true, cmd - ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE)
                        {
                            set_hover_info_panel_mode(true, mode);
                        }
                    }
                    cmd if (ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE
                        ..ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE
                            + InfoPanelMode::VERTICAL.len() as u16)
                        .contains(&cmd) =>
                    {
                        if let Some(mode) =
                            info_panel_mode_at(false, cmd - ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE)
                        {
                            set_hover_info_panel_mode(false, mode);
                        }
                    }
                    ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE => {
                        set_pin_shortcuts_global_mode();
                    }
                    ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY => {
                        set_pin_shortcuts_explorer_only();
                    }
                    ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY => {
                        set_pin_shortcuts_in_focus_only();
                    }
                    ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP => {
                        toggle_pin_shortcuts_global_mode_affect_always_on_top();
                    }
                    ID_TRAY_PIN_SHORTCUTS_PRIORITIZE => {
                        toggle_pin_shortcuts_prioritize();
                    }
                    ID_TRAY_PIN_OUT_OF_FOCUS_NOTHING => {
                        set_pin_out_of_focus(PinOutOfFocus::Nothing)
                    }
                    ID_TRAY_PIN_OUT_OF_FOCUS_CLOSE => set_pin_out_of_focus(PinOutOfFocus::Close),
                    ID_TRAY_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP => {
                        toggle_pin_out_of_focus_affect_always_on_top();
                    }
                    ID_TRAY_PIN_MINIMIZE_BUBBLE => set_pin_minimize_to(PinMinimizeTo::Bubble),
                    ID_TRAY_PIN_MINIMIZE_TASKBAR => set_pin_minimize_to(PinMinimizeTo::Taskbar),
                    ID_TRAY_PIN_SCALING_UNTIL_RESIZED => {
                        set_pin_scaling_mode(PinScalingMode::UntilResized)
                    }
                    ID_TRAY_PIN_SCALING_USE_SETTINGS => {
                        set_pin_scaling_mode(PinScalingMode::UseScalingSettings)
                    }
                    ID_TRAY_PIN_NAV_IMAGE_ALL => set_pin_nav_image(PinNavFileTypes::All),
                    ID_TRAY_PIN_NAV_IMAGE_CATEGORY => set_pin_nav_image(PinNavFileTypes::Category),
                    ID_TRAY_PIN_NAV_VIDEO_ALL => set_pin_nav_video(PinNavFileTypes::All),
                    ID_TRAY_PIN_NAV_VIDEO_CATEGORY => set_pin_nav_video(PinNavFileTypes::Category),
                    ID_TRAY_PIN_NAV_AUDIO_ALL => set_pin_nav_audio(PinNavFileTypes::All),
                    ID_TRAY_PIN_NAV_AUDIO_CATEGORY => set_pin_nav_audio(PinNavFileTypes::Category),
                    ID_TRAY_PIN_NAV_OTHERS_ALL => set_pin_nav_others(PinNavFileTypes::All),
                    ID_TRAY_PIN_NAV_OTHERS_CATEGORY => {
                        set_pin_nav_others(PinNavFileTypes::Category)
                    }
                    ID_TRAY_TRIGGER_DISABLE => set_trigger_key_mode(TriggerKeyMode::Disable),
                    ID_TRAY_TRIGGER_ENABLE => set_trigger_key_mode(TriggerKeyMode::Enable),
                    ID_TRAY_TRIGGER_ENABLED => toggle_trigger_key_enabled(),
                    ID_TRAY_TRIGGER_AFFECT_PIN => toggle_trigger_key_affect_pin_mode(),
                    ID_TRAY_PRIORITIZE_KEYBOARD => toggle_prioritize_keyboard(),
                    ID_TRAY_ENGINE_OFFICE_MS => set_office_engine(OfficeEngine::MicrosoftOffice),
                    ID_TRAY_ARTCRAFT_ENABLED => set_office_engine(OfficeEngine::ArtCraft),
                    // The rows under an engine's name, by the engine they are under and
                    // which of its two rows was picked: the detected program or the picker.
                    cmd if (ID_TRAY_OFFICE_PATH_BASE
                        ..ID_TRAY_OFFICE_PATH_BASE
                            + (OFFICE_PATH_ENGINES.len() * OFFICE_PATH_ITEMS) as u16)
                        .contains(&cmd) =>
                    {
                        let offset = cmd - ID_TRAY_OFFICE_PATH_BASE;
                        let engine =
                            OFFICE_PATH_ENGINES[(offset / OFFICE_PATH_ITEMS as u16) as usize];
                        if offset.is_multiple_of(OFFICE_PATH_ITEMS as u16) {
                            set_office_engine_path(engine, None);
                        } else {
                            browse_office_engine_path(engine);
                        }
                    }
                    // The rows under an ArtCraft member's name, by the member they are
                    // under and which of its two rows was picked: a program choice only,
                    // never the engine choice (see `set_artcraft_engine_path`).
                    cmd if (ID_TRAY_ARTCRAFT_PATH_BASE
                        ..ID_TRAY_ARTCRAFT_PATH_BASE
                            + (ART_CRAFT_ENGINES.len() * OFFICE_PATH_ITEMS) as u16)
                        .contains(&cmd) =>
                    {
                        let offset = cmd - ID_TRAY_ARTCRAFT_PATH_BASE;
                        let engine =
                            ART_CRAFT_ENGINES[(offset / OFFICE_PATH_ITEMS as u16) as usize];
                        if offset.is_multiple_of(OFFICE_PATH_ITEMS as u16) {
                            set_artcraft_engine_path(engine, None);
                        } else {
                            browse_artcraft_engine_path(engine);
                        }
                    }
                    // Which engine is asked behind the chosen one, by the position the
                    // `Fallback` submenu listed it at.
                    cmd if (ID_TRAY_OFFICE_FALLBACK_BASE
                        ..ID_TRAY_OFFICE_FALLBACK_BASE + OFFICE_FALLBACK_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        if let Some(fallback) = OFFICE_FALLBACK_CHOICES
                            .get((cmd - ID_TRAY_OFFICE_FALLBACK_BASE) as usize)
                        {
                            set_office_fallback(*fallback);
                        }
                    }
                    ID_TRAY_VIDEO_ENGINE_FALLBACK => toggle_video_engine_fallback(),
                    // Which engine plays a video, by the position it was listed at: the
                    // `Video Engine` submenu is the same base-plus-position arrangement every value
                    // menu here is.
                    cmd if (ID_TRAY_VIDEO_ENGINE_BASE
                        ..ID_TRAY_VIDEO_ENGINE_BASE + VIDEO_ENGINE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_video_engine(
                            VIDEO_ENGINE_CHOICES[(cmd - ID_TRAY_VIDEO_ENGINE_BASE) as usize],
                        )
                    }
                    // A backdrop, by the position it was listed at: an image's or a
                    // document's, whichever half of the `Background` submenu it was in.
                    cmd if (ID_TRAY_IMAGE_BACKGROUND_BASE
                        ..ID_TRAY_IMAGE_BACKGROUND_BASE + BACKGROUND_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_image_background(cmd - ID_TRAY_IMAGE_BACKGROUND_BASE)
                    }
                    // And the band beside a zoomed picture's own backdrop, which is the
                    // picture's `Pin Mode → Zoom Background` half rather than one of the `Background`
                    // submenu's: it is three wide, and its range sits in the slack between
                    // the picture's `Shuffle` row and the theme items.
                    cmd if (ID_TRAY_ZOOM_BACKGROUND_BASE
                        ..ID_TRAY_ZOOM_BACKGROUND_BASE + ZOOM_BACKGROUND_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_zoom_background(cmd - ID_TRAY_ZOOM_BACKGROUND_BASE)
                    }
                    cmd if (ID_TRAY_FONT_BACKGROUND_BASE
                        ..ID_TRAY_FONT_BACKGROUND_BASE + BACKGROUND_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_font_background(cmd - ID_TRAY_FONT_BACKGROUND_BASE)
                    }
                    cmd if (ID_TRAY_DDS_BACKGROUND_BASE
                        ..ID_TRAY_DDS_BACKGROUND_BASE + DDS_BACKGROUND_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_dds_background(cmd - ID_TRAY_DDS_BACKGROUND_BASE)
                    }
                    cmd if (ID_TRAY_DESIGN_BACKGROUND_BASE
                        ..ID_TRAY_DESIGN_BACKGROUND_BASE + BACKGROUND_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_design_background(cmd - ID_TRAY_DESIGN_BACKGROUND_BASE)
                    }
                    cmd if (ID_TRAY_VECTOR_BACKGROUND_BASE
                        ..ID_TRAY_VECTOR_BACKGROUND_BASE + BACKGROUND_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_vector_background(cmd - ID_TRAY_VECTOR_BACKGROUND_BASE)
                    }
                    cmd if (ID_TRAY_HTML_BACKGROUND_BASE
                        ..ID_TRAY_HTML_BACKGROUND_BASE + HTML_BACKGROUND_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_html_background(cmd - ID_TRAY_HTML_BACKGROUND_BASE)
                    }
                    // The row above the levels of each half of the `Volume` submenu, the sound's and
                    // the video's: switches rather than levels, and read where a player is started
                    // rather than here.
                    ID_TRAY_NORMALIZE_VOLUME => toggle_normalize_volume(),
                    ID_TRAY_NORMALIZE_VIDEO_VOLUME => toggle_normalize_video_volume(),
                    // And the row under each of those: whether a level turned on a pin is the level
                    // the next preview is played at, which is the same bargain — read by the next
                    // player rather than by anything on screen.
                    ID_TRAY_REMEMBER_VOLUME => toggle_remember_audio_volume(),
                    ID_TRAY_REMEMBER_VIDEO_VOLUME => toggle_remember_video_volume(),
                    // The row under `Preview Settings → Video`: whether a
                    // film's own subtitle tracks are probed for and copied out at all,
                    // which is read where a probe runs and where a player is started
                    // rather than by anything on screen.
                    ID_TRAY_VIDEO_SUBTITLES => toggle_video_subtitles(),
                    // Whether a hovered film or sound goes round at the end of it: the
                    // `Loop` rows, one per kind.
                    ID_TRAY_VIDEO_LOOP => toggle_loop(true),
                    ID_TRAY_AUDIO_LOOP => toggle_loop(false),
                    // Whether a *pinned* film, sound or picture takes the next file of its walk at
                    // random: the `Shuffle` rows, one per kind, which its end of file and its
                    // own next key and button all ask.
                    ID_TRAY_VIDEO_SHUFFLE => toggle_pin_shuffle(PinShuffle::Video),
                    ID_TRAY_AUDIO_SHUFFLE => toggle_pin_shuffle(PinShuffle::Audio),
                    // Whether a pinned sound's playlist band puts its camera on the file its
                    // walk stepped onto: the band's own row, under `Audio → Pin Mode → Playlist`.
                    ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS => toggle_pin_camera_follows(),
                    // And whether a sound taken up pinned is given a band at all: the same submenu's
                    // other row (see `toggle_pin_playlist_always_open`).
                    ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN => {
                        toggle_pin_playlist_always_open()
                    }
                    ID_TRAY_IMAGE_SHUFFLE => toggle_pin_shuffle(PinShuffle::Image),
                    // Which metadata families are read, listed and applied to a picture.
                    ID_TRAY_METADATA_EXIF => toggle_metadata(MetadataFamily::Exif),
                    ID_TRAY_METADATA_IPTC => toggle_metadata(MetadataFamily::Iptc),
                    ID_TRAY_METADATA_XMP => toggle_metadata(MetadataFamily::Xmp),
                    ID_TRAY_METADATA_C2PA => toggle_metadata(MetadataFamily::C2pa),
                    ID_TRAY_METADATA_ICC => toggle_metadata(MetadataFamily::Icc),
                    ID_TRAY_METADATA_MAKER_NOTES => toggle_metadata(MetadataFamily::MakerNotes),
                    // What a pinned film or sound does at the end of it, by the position
                    // the end of file was listed at — the film's own range and the sound's.
                    cmd if (ID_TRAY_PIN_MODE_VIDEO_END_OF_FILE_BASE
                        ..ID_TRAY_PIN_MODE_VIDEO_END_OF_FILE_BASE
                            + PIN_END_OF_FILE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_pin_end_of_file(cmd - ID_TRAY_PIN_MODE_VIDEO_END_OF_FILE_BASE, true)
                    }
                    cmd if (ID_TRAY_PIN_MODE_AUDIO_END_OF_FILE_BASE
                        ..ID_TRAY_PIN_MODE_AUDIO_END_OF_FILE_BASE
                            + PIN_END_OF_FILE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_pin_end_of_file(cmd - ID_TRAY_PIN_MODE_AUDIO_END_OF_FILE_BASE, false)
                    }
                    // A level of either half of the `Volume` rows inside `Volume →
                    // Video` and `Volume → Audio`, by the position it was
                    // listed at. The two halves offer the same levels, so one table answers for
                    // both and each range is what says which setting was meant.
                    cmd if (ID_TRAY_VIDEO_VOLUME_BASE
                        ..ID_TRAY_VIDEO_VOLUME_BASE + VOLUME_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_video_volume(cmd - ID_TRAY_VIDEO_VOLUME_BASE)
                    }
                    cmd if (ID_TRAY_AUDIO_VOLUME_BASE
                        ..ID_TRAY_AUDIO_VOLUME_BASE + VOLUME_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_audio_volume(cmd - ID_TRAY_AUDIO_VOLUME_BASE)
                    }
                    // And where a sound starts, by the position the way it names was listed at —
                    // its own range, below both halves of the volume in the menu and past them
                    // here (see `AUDIO_SEEK_CHOICES`).
                    cmd if (ID_TRAY_AUDIO_SEEK_BASE
                        ..ID_TRAY_AUDIO_SEEK_BASE + AUDIO_SEEK_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_audio_seek(cmd - ID_TRAY_AUDIO_SEEK_BASE)
                    }
                    // And the pin's own answer to the same question, from the
                    // range directly below the hover's: where a *pinned* sound
                    // starts is the pin's setting's to decide (see
                    // `pin_mode_audio_seek`).
                    cmd if (ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE
                        ..ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE + AUDIO_SEEK_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_pin_mode_audio_seek(cmd - ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE)
                    }
                    ID_TRAY_POSITION_FOLLOW => set_follow_cursor(true),
                    ID_TRAY_POSITION_BEST => set_follow_cursor(false),
                    ID_TRAY_BYPASS_PLACEMENT => toggle_bypass_placement(),
                    // A way of keeping a preview off the hovered item, by the position it
                    // was listed at.
                    cmd if (ID_TRAY_AVOID_BASE
                        ..ID_TRAY_AVOID_BASE + AVOID_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_avoid_mode(cmd - ID_TRAY_AVOID_BASE)
                    }
                    // A delay of one of the three `Timing` submenus, by the position it was
                    // listed at. The three offer the same delays, so one table answers for
                    // all of them and each range is what says which setting was meant.
                    cmd if (ID_TRAY_DELAY_BASE
                        ..ID_TRAY_DELAY_BASE + TIMING_DELAY_CHOICES_MS.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_hover_delay(cmd - ID_TRAY_DELAY_BASE)
                    }
                    cmd if (ID_TRAY_REHOVER_DELAY_BASE
                        ..ID_TRAY_REHOVER_DELAY_BASE + TIMING_DELAY_CHOICES_MS.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_same_file_rehover_delay(cmd - ID_TRAY_REHOVER_DELAY_BASE)
                    }
                    cmd if (ID_TRAY_SETTLING_DELAY_BASE
                        ..ID_TRAY_SETTLING_DELAY_BASE + TIMING_DELAY_CHOICES_MS.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_settling_delay(cmd - ID_TRAY_SETTLING_DELAY_BASE)
                    }
                    // How often the loop looks at the pointer's world, by the position its
                    // item was listed at: the one command here that sets the app's own rate
                    // rather than a delay a hover waits out.
                    cmd if (ID_TRAY_TICK_BASE
                        ..ID_TRAY_TICK_BASE + TICK_CHOICES_MS.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_tick_ms(cmd - ID_TRAY_TICK_BASE)
                    }
                    ID_TRAY_OPEN_CONFIG => open_config_file(),
                    ID_TRAY_LANGUAGE_SYSTEM => set_language_system(),
                    // A language row, by the position the `Language` submenu listed it at rather
                    // than any position in the folder.
                    cmd if (ID_TRAY_LANGUAGE_BASE
                        ..ID_TRAY_LANGUAGE_BASE + MAX_TRAY_LANGUAGES as u16)
                        .contains(&cmd) =>
                    {
                        set_language_from_menu((cmd - ID_TRAY_LANGUAGE_BASE) as usize)
                    }
                    ID_TRAY_LANGUAGE_OPEN_FOLDER => open_language_folder(),
                    ID_TRAY_LANGUAGE_MERGE => merge_language_file(),
                    ID_TRAY_LANGUAGE_USE_BUILTIN => use_builtin_language(),
                    ID_TRAY_RESET_SETTINGS => reset_settings_from_tray(),
                    ID_TRAY_RESET_LISTS => reset_lists_from_tray(),
                    // A row of the `Components` submenu, by the position it was listed at. Only the
                    // rows this machine is missing and has a page for carry an id, and the row an
                    // id stands for is read again from the machine rather than kept from the menu
                    // build, so nothing has to be remembered between the click and the row (see
                    // `open_codec_page`).
                    cmd if (ID_TRAY_CODEC_BASE..ID_TRAY_CODEC_BASE + CODEC_COMMANDS)
                        .contains(&cmd) =>
                    {
                        open_codec_page(cmd - ID_TRAY_CODEC_BASE)
                    }
                    // A row of the `Components → Install` submenu, by the position it was listed at: the
                    // table is what this app can install rather than what is missing, so the id means
                    // the same engine on both sides of the click (see `install_engine`).
                    cmd if (ID_TRAY_INSTALL_BASE..ID_TRAY_INSTALL_BASE + INSTALL_COMMANDS)
                        .contains(&cmd) =>
                    {
                        install_engine(cmd - ID_TRAY_INSTALL_BASE)
                    }
                    // A row of the `Engine → Video Engine → MPV` submenu, by the position it was
                    // listed at: a detected install, or the picker after them. The installs are
                    // re-enumerated in the same order the menu listed them, so the id means the
                    // same thing on both sides (see `set_mpv_path`, `browse_mpv_path`).
                    cmd if (ID_TRAY_MPV_BASE..ID_TRAY_MPV_BASE + MPV_COMMANDS).contains(&cmd) => {
                        let installs = crate::formats::codecs::mpv_installs().len();
                        let offset = (cmd - ID_TRAY_MPV_BASE) as usize;
                        if offset == video_path_row_offset(installs, installs) {
                            browse_mpv_path();
                        } else {
                            set_mpv_path((offset - usize::from(installs == 0)) as u16);
                        }
                    }
                    // A row of the `Engine → Video Engine → FFmpeg` submenu, the same way: a
                    // detected installation, or the picker after them (see `set_ffmpeg_path`,
                    // `browse_ffmpeg_path`).
                    cmd if (ID_TRAY_FFMPEG_PATH_BASE
                        ..ID_TRAY_FFMPEG_PATH_BASE + FFMPEG_COMMANDS)
                        .contains(&cmd) =>
                    {
                        let installs = crate::formats::codecs::ffmpeg_installs().len();
                        let offset = (cmd - ID_TRAY_FFMPEG_PATH_BASE) as usize;
                        if offset == video_path_row_offset(installs, installs) {
                            browse_ffmpeg_path();
                        } else {
                            set_ffmpeg_path((offset - usize::from(installs == 0)) as u16);
                        }
                    }
                    // How large a picture is drawn, by the position its item was listed at.
                    cmd if (ID_TRAY_SCALE_BASE
                        ..ID_TRAY_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_preview_scale(cmd - ID_TRAY_SCALE_BASE)
                    }
                    ID_TRAY_THEME_LIGHT => set_theme(TextTheme::Light),
                    ID_TRAY_THEME_DARK => set_theme(TextTheme::Dark),
                    // The `theme` folder's items, by the position the submenu gave
                    // them rather than any position in the folder.
                    cmd if (ID_TRAY_THEME_CUSTOM_BASE
                        ..ID_TRAY_THEME_CUSTOM_BASE + MAX_TRAY_CUSTOM_THEMES as u16)
                        .contains(&cmd) =>
                    {
                        set_theme_from_menu((cmd - ID_TRAY_THEME_CUSTOM_BASE) as usize)
                    }
                    ID_TRAY_MARKDOWN_RENDERED => set_markdown_mode(MarkdownMode::Rendered),
                    ID_TRAY_MARKDOWN_SOURCE => set_markdown_mode(MarkdownMode::Source),
                    ID_TRAY_RENDER_HTML => toggle_render_html(),
                    ID_TRAY_TEXT_SHOW_EXTENSIONLESS => toggle_text_show_extensionless(),
                    ID_TRAY_TEXT_DONT_PREVIEW_SECRETS => toggle_text_dont_preview_secrets(),
                    ID_TRAY_PDF_AUTOFOCUS => toggle_pdf_autofocus(),
                    ID_TRAY_PDF_FULL_MODE => toggle_pdf_full_mode(),
                    ID_TRAY_SOLO_PIN_MODE => toggle_solo_pin_mode(),
                    ID_TRAY_CUSTOM_PREVIEW_ENABLE => toggle_custom_preview_enabled(),
                    ID_TRAY_CUSTOM_PREVIEW_EDIT => crate::ui::custom_preview_settings::open(),
                    ID_TRAY_TYPE_IMAGES => toggle_preview_type(PreviewType::Images),
                    ID_TRAY_TYPE_VIDEOS => toggle_preview_type(PreviewType::Videos),
                    ID_TRAY_TYPE_AUDIO => toggle_preview_type(PreviewType::Audio),
                    ID_TRAY_TYPE_TEXT => toggle_preview_type(PreviewType::Text),
                    ID_TRAY_TYPE_EBOOK => toggle_preview_type(PreviewType::Ebook),
                    ID_TRAY_TYPE_ARCHIVES => toggle_preview_type(PreviewType::Archives),
                    ID_TRAY_TYPE_DOCUMENT => toggle_preview_type(PreviewType::Document),
                    ID_TRAY_TYPE_FONTS => toggle_preview_type(PreviewType::Fonts),
                    ID_TRAY_TYPE_DESIGN => toggle_preview_type(PreviewType::Design),
                    ID_TRAY_TYPE_VECTOR => toggle_preview_type(PreviewType::Vector),
                    ID_TRAY_TYPE_MODELS => toggle_preview_type(PreviewType::Models),
                    // An engine's TTL, by the position it was listed at: the player, then the
                    // three engines this app keeps warm between documents.
                    cmd if (ID_TRAY_MPV_IDLE_BASE
                        ..ID_TRAY_MPV_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_mpv_engine_idle(cmd - ID_TRAY_MPV_IDLE_BASE)
                    }
                    // Every Office engine's idle time, in the one range they all share.
                    cmd if (ID_TRAY_ENGINE_IDLE_BASE
                        ..ID_TRAY_ENGINE_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_office_engine_idle(cmd - ID_TRAY_ENGINE_IDLE_BASE)
                    }
                    // The browser engine's idle time, the same way.
                    cmd if (ID_TRAY_WEBVIEW_IDLE_BASE
                        ..ID_TRAY_WEBVIEW_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_webview_idle(cmd - ID_TRAY_WEBVIEW_IDLE_BASE)
                    }
                    // And the environment a pinned PDF is drawn by, after its last viewer.
                    cmd if (ID_TRAY_WEBVIEW_PDF_IDLE_BASE
                        ..ID_TRAY_WEBVIEW_PDF_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_webview_pdf_idle(cmd - ID_TRAY_WEBVIEW_PDF_IDLE_BASE)
                    }
                    // And the viewer a model is drawn by, which is the one kept engine with a
                    // window of its own in the range beside it.
                    cmd if (ID_TRAY_F3D_IDLE_BASE
                        ..ID_TRAY_F3D_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_f3d_idle(cmd - ID_TRAY_F3D_IDLE_BASE)
                    }
                    // An away time for the `Away Timer`, by the position it was listed at.
                    cmd if (ID_TRAY_AFK_TIMER_BASE
                        ..ID_TRAY_AFK_TIMER_BASE + AFK_TIMER_CHOICES_SECS.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_afk_timer(cmd - ID_TRAY_AFK_TIMER_BASE)
                    }
                    // Whether a video is decoded on the graphics card, which is the
                    // `Hardware Acceleration (MPV Only)` row of the `Performance`
                    // submenu and so has an id of its own rather than
                    // a range.
                    ID_TRAY_VIDEO_HW_ACCEL => toggle_video_hw_accel(),
                    // Whether the away timer reaches the app's memory caches as well as its
                    // engines — the `Performance → Memory → Respect Away Timer` row, above the
                    // sizes under it and so an id of its own rather than a range.
                    ID_TRAY_RESPECT_AWAY_TIMER => toggle_respect_away_timer(),
                    // A cache size, by the position it was listed at. Each cache is bounded by the
                    // sizes it offers rather than by the base of the next one, so an item of a
                    // submenu added past these is not read as a cache size.
                    cmd if (ID_TRAY_IMAGE_CACHE_BASE
                        ..ID_TRAY_IMAGE_CACHE_BASE + IMAGE_CACHE_SIZE_CHOICES_MB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_image_cache_mb(cmd - ID_TRAY_IMAGE_CACHE_BASE)
                    }
                    cmd if (ID_TRAY_DOCUMENT_CACHE_BASE
                        ..ID_TRAY_DOCUMENT_CACHE_BASE
                            + DISK_CACHE_SIZE_CHOICES_MB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_document_cache_mb(cmd - ID_TRAY_DOCUMENT_CACHE_BASE)
                    }
                    cmd if (ID_TRAY_IMAGE_DISK_CACHE_BASE
                        ..ID_TRAY_IMAGE_DISK_CACHE_BASE
                            + DISK_CACHE_SIZE_CHOICES_MB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_image_disk_cache_mb(cmd - ID_TRAY_IMAGE_DISK_CACHE_BASE)
                    }
                    cmd if (ID_TRAY_GENERAL_DISK_CACHE_BASE
                        ..ID_TRAY_GENERAL_DISK_CACHE_BASE
                            + DISK_CACHE_SIZE_CHOICES_MB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_general_disk_cache_mb(cmd - ID_TRAY_GENERAL_DISK_CACHE_BASE)
                    }
                    // The ceiling one hover is answered under, by the position it was
                    // listed at.
                    cmd if (ID_TRAY_DECODE_BUDGET_BASE
                        ..ID_TRAY_DECODE_BUDGET_BASE + DECODE_BUDGET_CHOICES_GB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_decode_budget_gb(cmd - ID_TRAY_DECODE_BUDGET_BASE)
                    }
                    // And the room a pinned picture's run of frames is given, by the
                    // position it was listed at: the one ceiling here that bounds
                    // what is kept rather than what one decode may ask for.
                    cmd if (ID_TRAY_ANIMATED_WEBP_BUDGET_BASE
                        ..ID_TRAY_ANIMATED_WEBP_BUDGET_BASE
                            + ANIMATED_WEBP_BUDGET_CHOICES_MB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_animated_webp_budget_mb(cmd - ID_TRAY_ANIMATED_WEBP_BUDGET_BASE)
                    }
                    // And the one budget here that is not a stack of frames: the pages that were
                    // parsed, the listings an archive was walked for and the picture the image
                    // converter develops, held to one total between them (see `others_cache`).
                    cmd if (ID_TRAY_OTHERS_CACHE_BASE
                        ..ID_TRAY_OTHERS_CACHE_BASE
                            + OTHERS_CACHE_SIZE_CHOICES_MB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_others_cache_mb(cmd - ID_TRAY_OTHERS_CACHE_BASE)
                    }
                    // A share of the display a document is drawn at, by the position it
                    // was listed at: the vector scale, and the two page scales beside it.
                    cmd if (ID_TRAY_VECTOR_SCALE_BASE
                        ..ID_TRAY_VECTOR_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_vector_scale(cmd - ID_TRAY_VECTOR_SCALE_BASE)
                    }
                    cmd if (ID_TRAY_EBOOK_SCALE_BASE
                        ..ID_TRAY_EBOOK_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_ebook_scale(cmd - ID_TRAY_EBOOK_SCALE_BASE)
                    }
                    cmd if (ID_TRAY_DOCUMENT_SCALE_BASE
                        ..ID_TRAY_DOCUMENT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_document_scale(cmd - ID_TRAY_DOCUMENT_SCALE_BASE)
                    }
                    cmd if (ID_TRAY_FONT_SCALE_BASE
                        ..ID_TRAY_FONT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_font_scale(cmd - ID_TRAY_FONT_SCALE_BASE)
                    }
                    // And how much of the display a design document is drawn over, the same
                    // question asked of the picture a file keeps of the whole of one.
                    cmd if (ID_TRAY_DESIGN_SCALE_BASE
                        ..ID_TRAY_DESIGN_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_design_scale(cmd - ID_TRAY_DESIGN_SCALE_BASE)
                    }
                    // And how much of the display a model is drawn over, the same question
                    // asked of a scene an installed f3d draws at whatever box it is given.
                    cmd if (ID_TRAY_MODEL_SCALE_BASE
                        ..ID_TRAY_MODEL_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_model_scale(cmd - ID_TRAY_MODEL_SCALE_BASE)
                    }
                    // And how much of the display a page of text is measured in, the same
                    // question the rows above it are asked of a document.
                    cmd if (ID_TRAY_TEXT_SCALE_BASE
                        ..ID_TRAY_TEXT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_text_scale(cmd - ID_TRAY_TEXT_SCALE_BASE)
                    }
                    // How large a video is drawn, by the position its item was listed at: the
                    // same shares the pictures above it are offered, in a range of their own
                    // because the two settings are read one each.
                    cmd if (ID_TRAY_VIDEO_SCALE_BASE
                        ..ID_TRAY_VIDEO_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_video_scale(cmd - ID_TRAY_VIDEO_SCALE_BASE)
                    }
                    // And how large an animated picture is drawn, the same way again. Which
                    // files that is — a GIF or a WebP that moves, a PNG that does — is settled
                    // by the file's own content when its hover is laid out.
                    cmd if (ID_TRAY_ANIMATED_SCALE_BASE
                        ..ID_TRAY_ANIMATED_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_animated_scale(cmd - ID_TRAY_ANIMATED_SCALE_BASE)
                    }
                    // And how much of the display a sound's card is laid out over,
                    // the same question the document scales beside it answer — a card
                    // holds no bitmap of the file to take a share of, so the share is
                    // of the room the display has, and the setting written is the
                    // sound's own.
                    cmd if (ID_TRAY_AUDIO_SCALE_BASE
                        ..ID_TRAY_AUDIO_SCALE_BASE + AUDIO_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_audio_scale(cmd - ID_TRAY_AUDIO_SCALE_BASE)
                    }
                    ID_TRAY_FONT_400 => set_text_font_scale(400),
                    ID_TRAY_FONT_300 => set_text_font_scale(300),
                    ID_TRAY_FONT_250 => set_text_font_scale(250),
                    ID_TRAY_FONT_200 => set_text_font_scale(200),
                    ID_TRAY_FONT_175 => set_text_font_scale(175),
                    ID_TRAY_FONT_150 => set_text_font_scale(150),
                    ID_TRAY_FONT_125 => set_text_font_scale(125),
                    ID_TRAY_FONT_110 => set_text_font_scale(110),
                    ID_TRAY_FONT_100 => set_text_font_scale(100),
                    ID_TRAY_FONT_90 => set_text_font_scale(90),
                    ID_TRAY_FONT_80 => set_text_font_scale(80),
                    ID_TRAY_FONT_70 => set_text_font_scale(70),
                    _ => {}
                }
                LRESULT(0)
            }
            WM_DESTROY => {
                let _ = KillTimer(hwnd, TIMER_CHECK);
                let _ = KillTimer(hwnd, TIMER_DUE);
                remove_tray_icon(hwnd);
                PostQuitMessage(0);
                LRESULT(0)
            }
            WM_DISPLAYCHANGE | WM_DPICHANGED => {
                explorer_hook::note_display_change();
                LRESULT(0)
            }
            WM_SETTINGCHANGE => {
                if wparam.0 == SPI_SETWORKAREA.0 as usize {
                    explorer_hook::note_display_change();
                }
                DefWindowProcW(hwnd, msg, wparam, lparam)
            }
            WM_POWERBROADCAST => {
                let power_event = wparam.0 as u32;
                if power_event == PBT_APMRESUMEAUTOMATIC || power_event == PBT_APMRESUMESUSPEND {
                    // System resumed from sleep — re-add tray icon in case
                    // DWM/Explorer restart affected its visibility.
                    remove_tray_icon(hwnd);
                    let _ = add_tray_icon(hwnd);
                }
                LRESULT(0)
            }
            _ => DefWindowProcW(hwnd, msg, wparam, lparam),
        }
    })
    .unwrap_or(LRESULT(0))
}

unsafe fn add_tray_icon(hwnd: HWND) -> bool {
    // The icon the app wears: its own, loaded from the resource the build script compiles it
    // under, with the Shell's default application icon as the fallback for a build that has
    // none (see `app_icon`).
    let hicon = crate::app::app_icon::app_icon();
    let mut nid = NOTIFYICONDATAW {
        cbSize: std::mem::size_of::<NOTIFYICONDATAW>() as u32,
        hWnd: hwnd,
        uID: 1,
        uFlags: NIF_ICON | NIF_MESSAGE | NIF_TIP,
        uCallbackMessage: WM_TRAYICON,
        hIcon: hicon,
        ..Default::default()
    };

    // Set tooltip
    let tip = "Rust Hover Preview";
    let tip_wide: Vec<u16> = tip.encode_utf16().chain(std::iter::once(0)).collect();
    let len = tip_wide.len().min(nid.szTip.len());
    nid.szTip[..len].copy_from_slice(&tip_wide[..len]);

    Shell_NotifyIconW(NIM_ADD, &nid).as_bool()
}

unsafe fn remove_tray_icon(hwnd: HWND) {
    let nid = NOTIFYICONDATAW {
        cbSize: std::mem::size_of::<NOTIFYICONDATAW>() as u32,
        hWnd: hwnd,
        uID: 1,
        ..Default::default()
    };
    let _ = Shell_NotifyIconW(NIM_DELETE, &nid);
}

/// Ask the tray to end itself, from the thread that answered a click: the app leaves the way `Exit`
/// takes it, and whatever was started before the click is already starting (see `WM_TRAY_LEAVE`).
pub(crate) fn leave_the_tray() {
    let hwnd = HWND(TRAY_HWND.load(Ordering::Acquire) as *mut core::ffi::c_void);

    if !hwnd.is_invalid() {
        let _ = unsafe { PostMessageW(hwnd, WM_TRAY_LEAVE, WPARAM(0), LPARAM(0)) };
    }
}

/// Tell the tray window that an install has finished, from the worker that ran it.
///
/// The message is posted rather than the slot cleared where the install ended, because clearing it
/// is the tray's own business: what the rows read while an install is in flight is read on the
/// thread the menu is built on, and the worker's job ends with the message. A tray window that is
/// gone — the app on its way out — leaves the slot set, which nothing reads again.
pub(crate) fn note_install_finished() {
    let hwnd = HWND(TRAY_HWND.load(Ordering::Acquire) as *mut core::ffi::c_void);

    if !hwnd.is_invalid() {
        let _ = unsafe { PostMessageW(hwnd, WM_TRAY_INSTALL_FINISHED, WPARAM(0), LPARAM(0)) };
    }
}

/// Tell the tray window that an update is owed an install the moment the screen is idle, so the
/// one-second due timer is armed for exactly as long as an install is outstanding.
pub(crate) fn note_install_awaited() {
    let hwnd = HWND(TRAY_HWND.load(Ordering::Acquire) as *mut core::ffi::c_void);

    if !hwnd.is_invalid() {
        let _ = unsafe { PostMessageW(hwnd, WM_TRAY_INSTALL_AWAITING, WPARAM(0), LPARAM(0)) };
    }
}

/// Tell the tray window that an update has been put on without asking, from the thread that
/// started its installer — which is the ending the app owes an install: this thread is the one
/// that owns the quit, and `PostQuitMessage` reaches only the calling thread's own queue.
///
/// The window is waited for rather than expected: the check a run makes as it starts can find,
/// fetch and start an installer before the tray window exists, and a message posted to no window
/// is an app that keeps running while the installer waits to replace it. A window that never
/// comes up means the installer is left to end this app itself.
pub(crate) fn note_update_installed() {
    let deadline = Instant::now() + Duration::from_secs(20);

    loop {
        let hwnd = HWND(TRAY_HWND.load(Ordering::Acquire) as *mut core::ffi::c_void);

        if !hwnd.is_invalid() {
            let _ = unsafe { PostMessageW(hwnd, WM_TRAY_UPDATE_INSTALLED, WPARAM(0), LPARAM(0)) };
            return;
        }

        if Instant::now() >= deadline {
            return;
        }

        std::thread::sleep(Duration::from_millis(50));
    }
}

/// Run the tray window and its message loop, which is where this app's main thread spends the
/// run.
///
/// The `trace` is the start's own (see `StartupTrace`), and what it is handed for is the two
/// steps between the launch and the icon a user is waiting for: the window the icon hangs on
/// and the icon itself. Everything else on this thread comes after that, and nothing of the
/// start is left between them — the housekeeping that used to be is on a thread of its own by
/// the time this is called (see `main`).
pub fn run_tray(trace: &mut StartupTrace) {
    unsafe {
        let Ok(hinstance) = GetModuleHandleW(None) else {
            eprintln!("Failed to get module handle for tray window.");
            return;
        };

        let wc = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(tray_window_proc),
            hInstance: hinstance.into(),
            lpszClassName: TRAY_CLASS,
            ..Default::default()
        };

        RegisterClassExW(&wc);

        // `TaskbarCreated` is a registered (not fixed) message ID; Explorer broadcasts it when it
        // restarts, and the tray window proc re-adds the icon when it sees that ID.
        TASKBAR_CREATED.store(
            RegisterWindowMessageW(w!("TaskbarCreated")),
            Ordering::Release,
        );

        // Create hidden window for tray messages
        let hwnd = CreateWindowExW(
            WS_EX_TOOLWINDOW,
            TRAY_CLASS,
            w!("Hover Preview Tray"),
            WS_POPUP,
            0,
            0,
            0,
            0,
            None,
            None,
            hinstance,
            None,
        );

        let hwnd = match hwnd {
            Ok(h) => h,
            Err(e) => {
                eprintln!("Failed to create tray window: {:?}", e);
                return;
            }
        };

        TRAY_HWND.store(hwnd.0 as isize, Ordering::Release);
        trace.step("tray window");

        // Add tray icon (retry briefly in case Explorer isn't ready yet)
        let mut added = add_tray_icon(hwnd);
        if !added {
            let mut retries = 20;
            while !added && retries > 0 && RUNNING.load(Ordering::SeqCst) {
                std::thread::sleep(std::time::Duration::from_millis(500));
                added = add_tray_icon(hwnd);
                retries -= 1;
            }
        }

        if !added {
            eprintln!("Failed to add tray icon after retries; exiting.");
            RUNNING.store(false, Ordering::SeqCst);
            remove_tray_icon(hwnd);
            return;
        }

        // The icon is in the tray, which is the last thing the start is between the launch and
        // anything the user can see: what the retries above cost shows in this step's own time.
        trace.step("tray icon");

        // The hours timer is what makes a run check without a menu ever being opened — the checks
        // used to be the start's and the menu's alone. The short tick is the only road an install
        // the checks are owed has once the user has finished what they were doing, and it is armed
        // only while an install is actually owed (`AWAITING_INSTALL`): an idle tray keeps no
        // one-second timer at all. `SetTimer` with no `TIMERPROC` posts `WM_TIMER` to this window,
        // so the loop wakes as it does for any other message and nothing polls.
        let _ = SetTimer(hwnd, TIMER_CHECK, updates::check_interval_ms(), None);

        // And what the start's own check may have found over something already on screen is taken
        // here rather than a second later: the install is owed the moment the check lands.
        updates::settle_the_owed_install();
        if updates::awaiting_install() {
            let _ = SetTimer(hwnd, TIMER_DUE, DUE_TICK_MS, None);
        }

        // Message loop.
        //
        // The loop blocks on the window's own messages rather than polling for them: a
        // window's messages are queued whether or not anyone looks, so there is nothing a
        // poll would find that a wait does not — and every wake this thread has is a
        // message. The icon's own clicks, the menu's commands, Explorer restarting, the
        // system coming back from sleep, and the quit the exit paths post are all of them,
        // and a poll is a hundred wakeups a second spent finding none.
        //
        // Nothing else ends this loop, and nothing has to: the threads that follow it are
        // signalled by the shutdown after it rather than by a flag looked at here.
        let mut msg = MSG::default();
        while RUNNING.load(Ordering::SeqCst) {
            // Zero is `WM_QUIT`, and −1 a failure that leaves the message empty: neither
            // is a message to dispatch, and both mean the loop is over.
            if GetMessageW(&mut msg, None, 0, 0).0 <= 0 {
                RUNNING.store(false, Ordering::SeqCst);
                break;
            }

            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }

        // Cleanup
        remove_tray_icon(hwnd);
    }
}
