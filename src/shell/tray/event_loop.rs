//! Tray window proc (`tray_window_proc`) and the main-thread message loop (`run_tray`).
//!
//! `tray_window_proc` is the `WNDPROC` for `TRAY_CLASS` and runs its whole `match` under
//! `catch_unwind`: the `extern "system"` ABI would abort the process on an unwinding panic,
//! while the catch returns `LRESULT(0)`. That is safe only while no production code takes a
//! poisoned lock fatally (see `tray_window_proc`).
//!
//! `run_tray` (main thread): register `TRAY_CLASS`, create the hidden `WS_POPUP | WS_EX_TOOLWINDOW`
//! window, store it in `TRAY_HWND`, add the icon (retrying 20 x 500 ms), arm `TIMER_CHECK`,
//! then pump messages until `GetMessageW` returns `<= 0` (`WM_QUIT`) or `RUNNING` is cleared.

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

/// `WNDPROC` for `TRAY_CLASS`: every tray message arrives here (icon callbacks, `WM_COMMAND`,
/// timers, `TaskbarCreated`, power/display changes).
///
/// SAFETY: `extern "system"`, so a panic unwinding out would abort the process at the ABI
/// boundary; the whole `match` runs under `catch_unwind`, which returns `LRESULT(0)` on a panic.
/// The catch deliberately spans menu build, `WM_COMMAND` handlers and the Explorer-restart icon
/// re-add alike.
///
/// INVARIANT: no production code takes a poisoned lock fatally — repo-wide `.lock().unwrap()` /
/// `.lock().expect(..)` appear only under `#[cfg(test)]`; production lock sites recover via
/// `if let Ok`, `.ok()`, `.map(..).unwrap_or(..)` or `unwrap_or_else(|e| e.into_inner())` (e.g.
/// `CONFIG` in `src/shell/tray/menus.rs`, `TRAY_CUSTOM_THEMES` in
/// `src/shell/tray/commands/setters.rs`, `OFFER`/`LAST_CHECK` in `src/app/updates.rs`). A panic
/// mid-build leaves the menu to open with defaults; do not add a fatal lock acquisition.
///
/// A panic in a `WM_COMMAND` handler is caught by the nested `tray_window_proc` call that
/// `TrackPopupMenu`'s modal loop dispatches into (`LRESULT(0)` returned to the loop);
/// `TrackPopupMenu` then returns normally and `src/shell/tray/submenus.rs::MenuGuard` /
/// `src/shell/tray/menus.rs::MenuOpenGuard` destroy the menu and clear `A_MENU_IS_OPEN`. A panic
/// during menu build (`populate_context_menu`) unwinds to this proc's outer `catch_unwind`; the
/// same guards clean up during unwinding (no menu is left on screen or leaked).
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
                // `TaskbarCreated` broadcast (Explorer restarted): re-add the icon below.
                remove_tray_icon(hwnd);
                let _ = add_tray_icon(hwnd);
                // GOTCHA: every Shell object the hook holds is an explorer.exe proxy into the
                // dead process; bump `EXPLORER_RESTARTS` so
                // `src/shell/explorer_hook/main_loop.rs` rebuilds them on the count change
                // (`src/shell/explorer_hook/view_sort.rs::note_explorer_restart`, 1500 ms probe
                // backoff). Without this nothing resolves until the app restarts.
                explorer_hook::note_explorer_restart();
                LRESULT(0)
            }
            WM_TRAYICON => {
                let event = lparam.0 as u32;
                // CONTRACT: tray clicks open the menu only on `WM_RBUTTONUP`/`WM_LBUTTONUP` and
                // only while `dialogs::is_confirming()` is false. App dialogs are ownerless (no
                // window of this app's) and modal to nothing, so a menu over one would be a second
                // way into the same question.
                if (event == WM_RBUTTONUP || event == WM_LBUTTONUP) && !dialogs::is_confirming() {
                    show_context_menu(hwnd);
                }
                LRESULT(0)
            }
            // CONTRACT: `WM_TRAY_LEAVE` ends this copy for a successor that is already starting;
            // posted by `leave_the_tray` from
            // `src/shell/tray/commands/toggles.rs::hand_over_to_the_successor` (shared tail of both
            // startup-row hand-overs). WHY posted: `PostQuitMessage` posts `WM_QUIT` only to the
            // calling thread's queue, and the message loop is the tray thread's.
            WM_TRAY_LEAVE => {
                RUNNING.store(false, Ordering::SeqCst);
                PostQuitMessage(0);
                LRESULT(0)
            }
            // CONTRACT: the `winget` install worker (`src/app/winget.rs::started`) already re-probed
            // the machine and recorded what it installed; `winget::settle()` only clears `IN_FLIGHT`
            // so the Install rows unlock. Menu rows rebuild on open, so the next opening lists the
            // new state.
            WM_TRAY_INSTALL_FINISHED => {
                winget::settle();
                LRESULT(0)
            }
            // Arm `TIMER_DUE` (`DUE_TICK_MS`, 1 s) only while `updates::awaiting_install()`;
            // `SetTimer` with the same id keeps a single timer.
            WM_TRAY_INSTALL_AWAITING => {
                if updates::awaiting_install() {
                    let _ = SetTimer(hwnd, TIMER_DUE, DUE_TICK_MS, None);
                }
                LRESULT(0)
            }
            // CONTRACT: silent install started (`src/app/updates.rs::install_silently` on a worker
            // thread) — the installer is running, so this copy must end before replacement: same
            // ending as `Exit` and the `Auto` answer. Not start-only: any check installs when
            // `updates::the_app_is_idle()` holds; found over a pin it stays owed in
            // `AWAITING_INSTALL` until the tray's `TIMER_DUE` tick takes it.
            WM_TRAY_UPDATE_INSTALLED => {
                RUNNING.store(false, Ordering::SeqCst);
                PostQuitMessage(0);
                LRESULT(0)
            }
            // `TIMER_CHECK`: re-arm `TIMER_CHECK` from `updates::check_interval_ms()` (reads current
            // `CONFIG.update_check_hours`; `SetTimer` with an existing id replaces its period,
            // never adds a second timer) and call `updates::request_check()` (spawns a worker
            // thread unless disabled or one is already running). `TIMER_DUE`: call
            // `updates::settle_the_owed_install()`; kill `TIMER_DUE` once nothing is owed.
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
                // UNIT: menu command id in the low 16 bits of `wparam` (high word is the
                // notification code, 0 for menu items).
                let cmd = (wparam.0 & 0xFFFF) as u16;
                match cmd {
                    ID_TRAY_EXIT => {
                        RUNNING.store(false, Ordering::SeqCst);
                        PostQuitMessage(0);
                    }
                    ID_TRAY_STARTUP => {
                        toggle_startup();
                    }
                    // The two rows under `Run at Startup`: `Run as Administrator` (logon starts this
                    // app elevated — scheduled task and/or exe `RUNASADMIN` mark; task writes can
                    // raise a UAC prompt via
                    // `src/shell/tray/commands/toggles.rs::hand_the_write_to_an_elevated_copy`) and
                    // `Elevate Hand-Offs` (elevated run gives children its own token instead of the
                    // desktop Shell token).
                    ID_TRAY_RUN_AS_ADMINISTRATOR => {
                        toggle_run_as_administrator();
                    }
                    ID_TRAY_ELEVATE_HAND_OFFS => {
                        toggle_elevate_hand_offs();
                    }
                    ID_TRAY_UPDATE => {
                        // CONTRACT: `updates::ask()` answers three ways — `Auto` runs the installer
                        // (`updates::install`), which replaces this exe and relaunches it, so a
                        // non-portable run ends here rather than waiting to be terminated; `Manual`
                        // opens the release page in the user's browser; `Cancel` does nothing.
                        match updates::ask() {
                            updates::Answer::Auto => {
                                // CONTRACT: `install()` returns `true` iff the installer start
                                // succeeded; a portable run opens the release page inside `install`
                                // (returns `false`), so nothing here ends. Same ending as `Exit`.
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
                    // `System → Check for Updates` (`config.check_for_updates`): whether checks hit
                    // GitHub on their own. An offer shows as the update row above the `System`
                    // submenu only while this is on and `updates::available()` is `Some`.
                    ID_TRAY_CHECK_UPDATES => {
                        toggle_check_for_updates();
                    }
                    // `System → Silent Auto-Update` (`config.silent_auto_update`), under the check
                    // row: whether a found update installs without asking when
                    // `updates::the_app_is_idle()` holds. Turning it on calls
                    // `updates::install_silently_in_background` (no-op without an offer): starts a
                    // worker when idle, else marks it owed (`AWAITING_INSTALL`) for `TIMER_DUE`.
                    ID_TRAY_SILENT_AUTO_UPDATE => {
                        toggle_silent_auto_update();
                    }
                    // `Enable Preview` row: same switch as the toggle key — flips the gate(s)
                    // `AppConfig::toggle_key_target_in_effect()` names (derived from `preview_mode`
                    // + `toggle_key_target`; see `toggle_by_the_toggle_key`).
                    ID_TRAY_ENABLE => {
                        toggle_by_the_toggle_key();
                    }
                    // `Preview Mode` submenu (4 radio answers): what this run may show — `Both`,
                    // `HoverPromotion`, `HoverOnly`, `PinOnly`. `set_preview_mode` also re-enables
                    // both toggle gates (`preview_enabled = pin_enabled = true`).
                    ID_TRAY_PREVIEW_MODE_BOTH => set_preview_mode(PreviewMode::Both),
                    ID_TRAY_PREVIEW_MODE_PROMOTION => set_preview_mode(PreviewMode::HoverPromotion),
                    ID_TRAY_PREVIEW_MODE_HOVER => set_preview_mode(PreviewMode::HoverOnly),
                    ID_TRAY_PREVIEW_MODE_PIN => set_preview_mode(PreviewMode::PinOnly),
                    // `Preview Mode → Toggle Key` submenu: which gate(s) one toggle-key press flips
                    // (`Both`/`HoverOnly`/`PinOnly`); outside `Both`,
                    // `AppConfig::toggle_key_target_in_effect` forces the mode's single gate
                    // (`set_toggle_key_target` also repairs a stranded pin gate).
                    ID_TRAY_TOGGLE_KEY_BOTH => set_toggle_key_target(ToggleKeyTarget::Both),
                    ID_TRAY_TOGGLE_KEY_HOVER => set_toggle_key_target(ToggleKeyTarget::HoverOnly),
                    ID_TRAY_TOGGLE_KEY_PIN => set_toggle_key_target(ToggleKeyTarget::PinOnly),
                    // `Preview Settings → General → Enable in Browse Dialogs`
                    // (`config.browse_dialog_preview_enabled`): whether a preview is made in a browse
                    // dialog listing. Owns no window and takes none down; `refresh_preview()` rebuilds
                    // the hover so a preview standing in a dialog goes with the switch
                    // (`toggle_browse_dialog_preview`).
                    ID_TRAY_BROWSE_DIALOG_PREVIEW_ENABLED => {
                        toggle_browse_dialog_preview();
                    }
                    // `Preview Settings → General → Enable in Everything`
                    // (`config.everything_previews`): voidtools Everything results are previewed
                    // listings. Owns no window (Everything's window is not ours); `refresh_preview()`
                    // rebuilds the hover (`toggle_everything_previews`).
                    ID_TRAY_EVERYTHING_PREVIEWS => {
                        toggle_everything_previews();
                    }
                    // `Preview Settings → General → Enable in Q-Dir` (`config.q_dir_previews`):
                    // Q-Dir panes are previewed listings. Q-Dir's windows are not ours; the switch
                    // stops the preview standing in one via `refresh_preview()`
                    // (`toggle_q_dir_previews`).
                    ID_TRAY_Q_DIR_PREVIEWS => {
                        toggle_q_dir_previews();
                    }
                    // `Preview Settings → General`: the two GPU-drawn file managers supported by name
                    // — `Enable in rustyfiles` (stock GPUI class + `rustyfiles.exe` process) and
                    // `Enable in Arke` (own `ArkeWindow` class). Both default on
                    // (`toggle_rustyfiles_previews`, `toggle_arke_previews`).
                    ID_TRAY_RUSTYFILES_PREVIEWS => {
                        toggle_rustyfiles_previews();
                    }
                    ID_TRAY_ARKE_PREVIEWS => {
                        toggle_arke_previews();
                    }
                    // Below the General submenu's separator: `Enable in GPUI App`, the generic GPUI
                    // switch (default off) for other GPUI programs whose rows/path bar the reader can
                    // read (`toggle_gpui_app_previews`).
                    ID_TRAY_GPUI_APP_PREVIEWS => {
                        toggle_gpui_app_previews();
                    }
                    // `Restore Pin Mode Window` row above `System` (appended only while
                    // `app::seam::the_pin_is_up()`): a command, writes no setting; asks the preview
                    // thread to bring the pin back over everything and take the keyboard
                    // (`restore_pin_mode` -> `PreviewMessage::PinRestore`).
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
                    // `Engine → Office Engine → <engine>` path rows: offset / `OFFICE_PATH_ITEMS`
                    // selects the engine (`OFFICE_PATH_ENGINES`), offset % 2 the row — 0 = detected
                    // program (`set_office_engine_path(engine, None)`, clears manual path), 1 =
                    // picker (`browse_office_engine_path`).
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
                    // `Engine → Office Engine → ArtCraft → <member>` path rows, same offset layout
                    // over `ART_CRAFT_ENGINES`: chooses the member's program only, never changes
                    // `office_engine` (`set_artcraft_engine_path`).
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
                    // `Engine → Office Engine → Fallback` submenu: which engine is asked behind the
                    // chosen one; index into `OFFICE_FALLBACK_CHOICES` (`set_office_fallback`).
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
                    // `Engine → Video Engine`: which player decodes a film; index into
                    // `VIDEO_ENGINE_CHOICES` (`set_video_engine`; latched at preview build).
                    cmd if (ID_TRAY_VIDEO_ENGINE_BASE
                        ..ID_TRAY_VIDEO_ENGINE_BASE + VIDEO_ENGINE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_video_engine(
                            VIDEO_ENGINE_CHOICES[(cmd - ID_TRAY_VIDEO_ENGINE_BASE) as usize],
                        )
                    }
                    // `Background → Image` half: picture backdrop; index into `BACKGROUND_CHOICES`
                    // (`set_image_background`).
                    cmd if (ID_TRAY_IMAGE_BACKGROUND_BASE
                        ..ID_TRAY_IMAGE_BACKGROUND_BASE + BACKGROUND_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_image_background(cmd - ID_TRAY_IMAGE_BACKGROUND_BASE)
                    }
                    // `Preview Settings → Image → Pin Mode → Zoom Background`: backdrop band behind
                    // a zoomed pinned picture; own 3-entry range (`ZOOM_BACKGROUND_CHOICES`,
                    // `set_zoom_background`), not part of the top-level `Background` submenu.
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
                    // `Volume → Video/Audio → Normalize (Expensive)`: switches above each half's
                    // levels (`normalize_video_volume` / `normalize_volume`); read where a player
                    // starts, not here (`toggle_normalize_volume`, `toggle_normalize_video_volume`).
                    // No-op/greyed without FFmpeg.
                    ID_TRAY_NORMALIZE_VOLUME => toggle_normalize_volume(),
                    ID_TRAY_NORMALIZE_VIDEO_VOLUME => toggle_normalize_video_volume(),
                    // `Volume → Video/Audio → Remember Level`: whether releasing a pin's volume knob
                    // writes the level to `video_volume`/`audio_volume` for later hovers and pin
                    // swaps (`toggle_remember_audio_volume`, `toggle_remember_video_volume`); read as
                    // the knob moves and on release, not by anything on screen.
                    ID_TRAY_REMEMBER_VOLUME => toggle_remember_audio_volume(),
                    ID_TRAY_REMEMBER_VIDEO_VOLUME => toggle_remember_video_volume(),
                    // `Preview Settings → Video → Subtitles` (`video_subtitles`, default false):
                    // whether a film's embedded subtitle tracks are probed and copied out for hover
                    // playback; read at probe and player launch, not by anything on screen
                    // (`toggle_video_subtitles`).
                    ID_TRAY_VIDEO_SUBTITLES => toggle_video_subtitles(),
                    // `Video → Loop` / `Audio → Loop`: whether a hovered film/sound loops at end of
                    // file (`video_loop` / `audio_loop`); read at player start (`toggle_loop`).
                    ID_TRAY_VIDEO_LOOP => toggle_loop(true),
                    ID_TRAY_AUDIO_LOOP => toggle_loop(false),
                    // `Pin Mode → Shuffle` (Image/Video/Audio): whether a *pinned* anchor takes its
                    // next file at random; each range is its own `pin_mode_*_shuffle`
                    // (`toggle_pin_shuffle`), read at the next step (Next key/button, end-of-file
                    // `Jump`).
                    ID_TRAY_VIDEO_SHUFFLE => toggle_pin_shuffle(PinShuffle::Video),
                    ID_TRAY_AUDIO_SHUFFLE => toggle_pin_shuffle(PinShuffle::Audio),
                    // `Audio → Pin Mode → Playlist → Camera Follows on Seek`: whether a pinned
                    // sound's playlist band scrolls its camera to the file the walk stepped onto
                    // (`pin_mode_audio_camera_follows`, `toggle_pin_camera_follows`).
                    ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS => toggle_pin_camera_follows(),
                    // `Audio → Pin Mode → Playlist → Always Open Playlist`: whether a sound taken up
                    // pinned comes up with its playlist band open
                    // (`pin_mode_audio_playlist_always_open`, `toggle_pin_playlist_always_open`).
                    ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN => {
                        toggle_pin_playlist_always_open()
                    }
                    ID_TRAY_IMAGE_SHUFFLE => toggle_pin_shuffle(PinShuffle::Image),
                    // `Preview Settings → Image → Apply Metadata`: six metadata families
                    // (`MetadataFamily`, `config.metadata_*`); `toggle_metadata` sends
                    // `PreviewMessage::Refresh` so the changed pixel key re-decodes.
                    ID_TRAY_METADATA_EXIF => toggle_metadata(MetadataFamily::Exif),
                    ID_TRAY_METADATA_IPTC => toggle_metadata(MetadataFamily::Iptc),
                    ID_TRAY_METADATA_XMP => toggle_metadata(MetadataFamily::Xmp),
                    ID_TRAY_METADATA_C2PA => toggle_metadata(MetadataFamily::C2pa),
                    ID_TRAY_METADATA_ICC => toggle_metadata(MetadataFamily::Icc),
                    ID_TRAY_METADATA_MAKER_NOTES => toggle_metadata(MetadataFamily::MakerNotes),
                    // `Pin Mode → End of File` under `Preview Settings → Video` (video=true) and
                    // `Audio` (video=false): what a pinned film/sound does at end of pass —
                    // `PIN_END_OF_FILE_CHOICES` = Pause/Loop/Continue (`Continue` is the tray's
                    // `Jump`); `set_pin_end_of_file`.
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
                    // `Volume → Video` and `Volume → Audio` levels: both halves share
                    // `VOLUME_CHOICES` (`set_video_volume` / `set_audio_volume`); each range names
                    // its setting.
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
                    // `Preview Settings → Audio → Seek`: where a hovered sound starts (`audio_seek`,
                    // `AUDIO_SEEK_CHOICES`; `set_audio_seek` commits only, next sound reads it).
                    cmd if (ID_TRAY_AUDIO_SEEK_BASE
                        ..ID_TRAY_AUDIO_SEEK_BASE + AUDIO_SEEK_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_audio_seek(cmd - ID_TRAY_AUDIO_SEEK_BASE)
                    }
                    // `Preview Settings → Audio → Pin Mode → Seek`: where a *pinned* sound starts
                    // (`pin_mode_audio_seek`, same `AUDIO_SEEK_CHOICES`); its range sits directly
                    // after `ID_TRAY_AUDIO_SEEK_BASE` (`set_pin_mode_audio_seek`).
                    cmd if (ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE
                        ..ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE + AUDIO_SEEK_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_pin_mode_audio_seek(cmd - ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE)
                    }
                    ID_TRAY_POSITION_FOLLOW => set_follow_cursor(true),
                    ID_TRAY_POSITION_BEST => set_follow_cursor(false),
                    ID_TRAY_BYPASS_PLACEMENT => toggle_bypass_placement(),
                    // `Placement → Avoid` submenu: how far a preview stays off the hovered/focused
                    // item (`avoid_mode`; `AVOID_CHOICES` = Off/Filename/FilenameColumn/Details,
                    // `set_avoid_mode`); measured with the next hover.
                    cmd if (ID_TRAY_AVOID_BASE
                        ..ID_TRAY_AVOID_BASE + AVOID_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_avoid_mode(cmd - ID_TRAY_AVOID_BASE)
                    }
                    // `Timing` submenu's three delay submenus (`Hover Delay`, `Rehover Delay`,
                    // `Settling Delay`): all share `TIMING_DELAY_CHOICES_MS`; each range names its
                    // setting (`set_hover_delay` / `set_same_file_rehover_delay` /
                    // `set_settling_delay`).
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
                    // `Performance → Explorer Poll` (`tick_ms`): how often the Explorer hook polls
                    // the pointer while Explorer has focus; the one command here that sets the app's
                    // own rate rather than a hover delay (`TICK_CHOICES_MS`, `set_tick_ms`).
                    cmd if (ID_TRAY_TICK_BASE
                        ..ID_TRAY_TICK_BASE + TICK_CHOICES_MS.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_tick_ms(cmd - ID_TRAY_TICK_BASE)
                    }
                    ID_TRAY_OPEN_CONFIG => open_config_file(),
                    ID_TRAY_LANGUAGE_SYSTEM => set_language_system(),
                    // `System → Language` row: index into the listed locales as the submenu built
                    // them (`set_language_from_menu`), not a folder position; out-of-range no-op.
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
                    // `Components` row: index into `codecs::{video,audio,images,engines}` rows in
                    // that order; only missing rows with a link get a nonzero id, and the click
                    // re-reads the row from the machine (`submenus::open_codec_page`).
                    cmd if (ID_TRAY_CODEC_BASE..ID_TRAY_CODEC_BASE + CODEC_COMMANDS)
                        .contains(&cmd) =>
                    {
                        open_codec_page(cmd - ID_TRAY_CODEC_BASE)
                    }
                    // `Components → Install` row: index into `codecs::installable()` (what this app
                    // can install, not what is missing); click re-reads the row and confirms
                    // (`submenus::install_engine` -> `winget::install`).
                    cmd if (ID_TRAY_INSTALL_BASE..ID_TRAY_INSTALL_BASE + INSTALL_COMMANDS)
                        .contains(&cmd) =>
                    {
                        install_engine(cmd - ID_TRAY_INSTALL_BASE)
                    }
                    // `Engine → Video Engine → MPV` rows: index into the re-enumerated
                    // `codecs::mpv_installs()` (same order as the menu) — offset
                    // `video_path_row_offset(installs, installs)` is the picker (`browse_mpv_path`),
                    // any other offset maps to an install (`set_mpv_path`; `installs == 0` shifts by
                    // one).
                    cmd if (ID_TRAY_MPV_BASE..ID_TRAY_MPV_BASE + MPV_COMMANDS).contains(&cmd) => {
                        let installs = crate::formats::codecs::mpv_installs().len();
                        let offset = (cmd - ID_TRAY_MPV_BASE) as usize;
                        if offset == video_path_row_offset(installs, installs) {
                            browse_mpv_path();
                        } else {
                            set_mpv_path((offset - usize::from(installs == 0)) as u16);
                        }
                    }
                    // `Engine → Video Engine → FFmpeg` rows: same layout over
                    // `codecs::ffmpeg_installs()` — picker = `video_path_row_offset(installs,
                    // installs)` (`browse_ffmpeg_path`), else install index (`set_ffmpeg_path`).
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
                    // `Scaling → Image` (`preview_scale`): index into `BITMAP_SCALE_CHOICES`
                    // (`set_preview_scale`; next hover).
                    cmd if (ID_TRAY_SCALE_BASE
                        ..ID_TRAY_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_preview_scale(cmd - ID_TRAY_SCALE_BASE)
                    }
                    ID_TRAY_THEME_LIGHT => set_theme(TextTheme::Light),
                    ID_TRAY_THEME_DARK => set_theme(TextTheme::Dark),
                    // `Theme` submenu custom entries: index into `TRAY_CUSTOM_THEMES` as listed (the
                    // `theme` folder truncated to `MAX_TRAY_CUSTOM_THEMES`), not a folder position;
                    // out-of-range no-op (`set_theme_from_menu`).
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
                    // `Engine → MPV TTL` (`video_engine_idle`): how long the hover film's resident
                    // mpv is kept between hovers; index into `ENGINE_IDLE_CHOICES`
                    // (`set_mpv_engine_idle`).
                    cmd if (ID_TRAY_MPV_IDLE_BASE
                        ..ID_TRAY_MPV_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_mpv_engine_idle(cmd - ID_TRAY_MPV_IDLE_BASE)
                    }
                    // `Engine → Office Engine TTL` (`office_engine_idle`): one TTL shared by
                    // Microsoft Office and LibreOffice (`set_office_engine_idle`).
                    cmd if (ID_TRAY_ENGINE_IDLE_BASE
                        ..ID_TRAY_ENGINE_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_office_engine_idle(cmd - ID_TRAY_ENGINE_IDLE_BASE)
                    }
                    // `Engine → WebView2 TTL` (`webview_idle`): kept hover browser engine
                    // (`set_webview_idle`).
                    cmd if (ID_TRAY_WEBVIEW_IDLE_BASE
                        ..ID_TRAY_WEBVIEW_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_webview_idle(cmd - ID_TRAY_WEBVIEW_IDLE_BASE)
                    }
                    // `Engine → WebView2 PDF TTL` (`webview_pdf_idle`): WebView2 environment behind
                    // a pinned PDF viewer, kept after its last viewer closes (`set_webview_pdf_idle`).
                    cmd if (ID_TRAY_WEBVIEW_PDF_IDLE_BASE
                        ..ID_TRAY_WEBVIEW_PDF_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_webview_pdf_idle(cmd - ID_TRAY_WEBVIEW_PDF_IDLE_BASE)
                    }
                    // `Engine → F3D TTL` (`f3d_idle`): how long a hover's f3d viewer stays warm
                    // after the hover ends — the one kept engine whose host outlives its hover
                    // (`src/ui/preview_window/hover_film_host.rs`, `set_f3d_idle`).
                    cmd if (ID_TRAY_F3D_IDLE_BASE
                        ..ID_TRAY_F3D_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_f3d_idle(cmd - ID_TRAY_F3D_IDLE_BASE)
                    }
                    // `Engine → Away Timer` (`afk_timer_seconds`): idle threshold for engines set to
                    // `EngineIdle::Away` (also gates the away flush); `AFK_TIMER_CHOICES_SECS`
                    // (`set_afk_timer`).
                    cmd if (ID_TRAY_AFK_TIMER_BASE
                        ..ID_TRAY_AFK_TIMER_BASE + AFK_TIMER_CHOICES_SECS.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_afk_timer(cmd - ID_TRAY_AFK_TIMER_BASE)
                    }
                    // `Performance → Hardware Acceleration (MPV Only)` (`video_hw_accel`, default
                    // true): mpv gets `--hwdec=auto` only; FFmpeg's player never gets `-hwaccel`; no
                    // `mpv.exe` => off regardless (`src/ui/preview_window/video_hw.rs`).
                    ID_TRAY_VIDEO_HW_ACCEL => toggle_video_hw_accel(),
                    // `Performance → Memory → Respect Away Timer` (`respect_away_timer`, default
                    // true): away timer also flushes RAM caches, not only engines; read live each
                    // tick (`toggle_respect_away_timer`).
                    ID_TRAY_RESPECT_AWAY_TIMER => toggle_respect_away_timer(),
                    // Cache-size rows: each range is bounded by its own table's length
                    // (`IMAGE_CACHE_SIZE_CHOICES_MB` for Image; `DISK_CACHE_SIZE_CHOICES_MB` for
                    // Document, Image disk cache and General), not by the next base; an item added
                    // past the table is not read as a cache size.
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
                    // `Performance → Memory → Decode Budget` (`decode_budget_gb`): per-hover
                    // decode/read ceiling, UNIT: GB (`DECODE_BUDGET_CHOICES_GB`,
                    // `set_decode_budget_gb`).
                    cmd if (ID_TRAY_DECODE_BUDGET_BASE
                        ..ID_TRAY_DECODE_BUDGET_BASE + DECODE_BUDGET_CHOICES_GB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_decode_budget_gb(cmd - ID_TRAY_DECODE_BUDGET_BASE)
                    }
                    // `Performance → Memory → Animated Image` (`animated_webp_budget_mb`): room a
                    // pinned animated picture's held frame run may take; bounds what is kept, not one
                    // decode (`ANIMATED_WEBP_BUDGET_CHOICES_MB`, `set_animated_webp_budget_mb`).
                    cmd if (ID_TRAY_ANIMATED_WEBP_BUDGET_BASE
                        ..ID_TRAY_ANIMATED_WEBP_BUDGET_BASE
                            + ANIMATED_WEBP_BUDGET_CHOICES_MB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_animated_webp_budget_mb(cmd - ID_TRAY_ANIMATED_WEBP_BUDGET_BASE)
                    }
                    // `Performance → Memory → Others` (`others_cache_mb`): one byte total shared by
                    // parsed text documents, archive/listing texts and the ImageMagick developed
                    // picture (`src/others_cache.rs`, `set_others_cache_mb`).
                    cmd if (ID_TRAY_OTHERS_CACHE_BASE
                        ..ID_TRAY_OTHERS_CACHE_BASE
                            + OTHERS_CACHE_SIZE_CHOICES_MB.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_others_cache_mb(cmd - ID_TRAY_OTHERS_CACHE_BASE)
                    }
                    // `Scaling → Vector` (`vector_scale`) and the two page scales beside it —
                    // `Ebook` (`ebook_scale`) and `Document` (`document_scale`): share of display room,
                    // `DOCUMENT_SCALE_CHOICES` (`set_vector_scale`, etc.; next hover).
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
                    // `Scaling → Design` (`design_scale`): share of display room for the picture a
                    // design document keeps (`DOCUMENT_SCALE_CHOICES`, `set_design_scale`).
                    cmd if (ID_TRAY_DESIGN_SCALE_BASE
                        ..ID_TRAY_DESIGN_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_design_scale(cmd - ID_TRAY_DESIGN_SCALE_BASE)
                    }
                    // `Scaling → 3D` (`model_scale`): share of display room for an f3d-rendered model
                    // (a scene has no own size; `src/formats/f3d_render.rs` draws at the requested box;
                    // `set_model_scale`).
                    cmd if (ID_TRAY_MODEL_SCALE_BASE
                        ..ID_TRAY_MODEL_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_model_scale(cmd - ID_TRAY_MODEL_SCALE_BASE)
                    }
                    // `Scaling → Text` (`text_scale`): ceiling on the work-area room a text page is
                    // measured in, not a zoom (`set_text_scale`).
                    cmd if (ID_TRAY_TEXT_SCALE_BASE
                        ..ID_TRAY_TEXT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_text_scale(cmd - ID_TRAY_TEXT_SCALE_BASE)
                    }
                    // `Scaling → Video` (`video_scale`, `BITMAP_SCALE_CHOICES`): `FitToScreen`/reduced
                    // shares = room given to the player's window, `Percent` = share of the film's own
                    // pixels (`set_video_scale`).
                    cmd if (ID_TRAY_VIDEO_SCALE_BASE
                        ..ID_TRAY_VIDEO_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_video_scale(cmd - ID_TRAY_VIDEO_SCALE_BASE)
                    }
                    // `Scaling → Animated` (`animated_scale`): same `BITMAP_SCALE_CHOICES`; only
                    // multi-frame GIF/WebP/PNG (or an unreadable sequence format) use it, a still one
                    // keeps `preview_scale` (`set_animated_scale`).
                    cmd if (ID_TRAY_ANIMATED_SCALE_BASE
                        ..ID_TRAY_ANIMATED_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16)
                        .contains(&cmd) =>
                    {
                        set_animated_scale(cmd - ID_TRAY_ANIMATED_SCALE_BASE)
                    }
                    // `Scaling → Audio` (`audio_scale`, `AUDIO_SCALE_CHOICES`): share of display room
                    // a sound's card is laid out over (a card has no file bitmap to scale; the share is
                    // of the room; `set_audio_scale`).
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
            // GOTCHA: only `SPI_SETWORKAREA` (taskbar/work area moved) is treated as a display
            // change; every setting change still falls through to `DefWindowProcW`.
            WM_SETTINGCHANGE => {
                if wparam.0 == SPI_SETWORKAREA.0 as usize {
                    explorer_hook::note_display_change();
                }
                DefWindowProcW(hwnd, msg, wparam, lparam)
            }
            WM_POWERBROADCAST => {
                let power_event = wparam.0 as u32;
                if power_event == PBT_APMRESUMEAUTOMATIC || power_event == PBT_APMRESUMESUSPEND {
                    // GOTCHA: on resume (`PBT_APMRESUMEAUTOMATIC` / `PBT_APMRESUMESUSPEND`) remove and
                    // re-add the icon — a DWM/Explorer restart across sleep can drop its visibility.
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
    // `crate::app::app_icon::app_icon` loads the exe's embedded resource ID `1` (`build.rs`
    // `winres::set_icon`), falling back to `IDI_APPLICATION`; the returned `HICON` is `LR_SHARED`
    // (borrowed — never `DestroyIcon`).
    let hicon = crate::app::app_icon::app_icon();
    // INVARIANT: the icon's Shell identity is `(hWnd, uID: 1)`; `remove_tray_icon` passes the
    // same pair, and both set `cbSize = size_of::<NOTIFYICONDATAW>()`.
    let mut nid = NOTIFYICONDATAW {
        cbSize: std::mem::size_of::<NOTIFYICONDATAW>() as u32,
        hWnd: hwnd,
        uID: 1,
        uFlags: NIF_ICON | NIF_MESSAGE | NIF_TIP,
        uCallbackMessage: WM_TRAYICON,
        hIcon: hicon,
        ..Default::default()
    };

    // Tray tooltip: fixed UTF-16 `szTip` buffer, copied NUL-terminated (`tip_wide`) and truncated
    // to the buffer width.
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

/// Post `WM_TRAY_LEAVE` to `TRAY_HWND` so the tray thread ends the app the way `Exit` does (see
/// `WM_TRAY_LEAVE`); no-op when `TRAY_HWND` is invalid.
/// XREF: caller `src/shell/tray/commands/toggles.rs::hand_over_to_the_successor`.
pub(crate) fn leave_the_tray() {
    let hwnd = HWND(TRAY_HWND.load(Ordering::Acquire) as *mut core::ffi::c_void);

    if !hwnd.is_invalid() {
        let _ = unsafe { PostMessageW(hwnd, WM_TRAY_LEAVE, WPARAM(0), LPARAM(0)) };
    }
}

/// Tell the tray window the `winget` install worker finished (`WM_TRAY_INSTALL_FINISHED`).
///
/// WHY posted rather than clearing `IN_FLIGHT` in the worker: clearing the slot is the tray's
/// business (`src/app/winget.rs::settle`), and `IN_FLIGHT` is read while rows are built on the
/// tray thread. GOTCHA: with no tray window (app exiting) the slot stays set; nothing reads it
/// again.
pub(crate) fn note_install_finished() {
    let hwnd = HWND(TRAY_HWND.load(Ordering::Acquire) as *mut core::ffi::c_void);

    if !hwnd.is_invalid() {
        let _ = unsafe { PostMessageW(hwnd, WM_TRAY_INSTALL_FINISHED, WPARAM(0), LPARAM(0)) };
    }
}

/// Tell the tray window an install is owed (`WM_TRAY_INSTALL_AWAITING`) so it arms `TIMER_DUE`
/// (`DUE_TICK_MS`, 1 s) iff `updates::awaiting_install()`; `TIMER_DUE` dies once nothing is owed.
pub(crate) fn note_install_awaited() {
    let hwnd = HWND(TRAY_HWND.load(Ordering::Acquire) as *mut core::ffi::c_void);

    if !hwnd.is_invalid() {
        let _ = unsafe { PostMessageW(hwnd, WM_TRAY_INSTALL_AWAITING, WPARAM(0), LPARAM(0)) };
    }
}

/// Tell the tray window a silent install started (`WM_TRAY_UPDATE_INSTALLED`); the proc clears
/// `RUNNING` and calls `PostQuitMessage(0)` — `PostQuitMessage` posts `WM_QUIT` only to the
/// calling thread's queue, so the quit must run on the tray thread.
///
/// GOTCHA: waits up to 20 s (50 ms poll) for `TRAY_HWND` — the launch-time update check can fetch
/// and start an installer before `run_tray` creates the window, and a message posted to no
/// window leaves the app running while the installer waits to replace it. On timeout the
/// installer is left to end the app itself.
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

/// Main-thread entry: register `TRAY_CLASS`, create the hidden tray window, add the icon, arm
/// the timers, and run the message loop until `WM_QUIT`/`GetMessageW <= 0` or `RUNNING` clears.
///
/// `trace` (`crate::StartupTrace`) records two startup steps: `tray window` (after
/// `TRAY_HWND.store`) and `tray icon` (after the icon lands, retry time included). Housekeeping
/// runs on its own threads before this is called (`src/main.rs::main`).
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

        // Registered (not fixed) message ID; Explorer broadcasts it when it restarts. Stored in
        // `TASKBAR_CREATED` (`Release`, loaded `Acquire` in the proc); 0 means
        // `RegisterWindowMessageW` failed and the proc's `taskbar_created != 0` guard never matches.
        TASKBAR_CREATED.store(
            RegisterWindowMessageW(w!("TaskbarCreated")),
            Ordering::Release,
        );

        // Hidden top-level window (`WS_POPUP | WS_EX_TOOLWINDOW`, no parent): must NOT be an
        // `HWND_MESSAGE` window — message-only windows do not receive the `TaskbarCreated` broadcast.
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

        // Add the icon, retrying 20 x 500 ms (up to 10 s) while `RUNNING` in case Explorer is not
        // ready; failure clears `RUNNING` and returns.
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

        // Startup trace step `tray icon` (last thing between launch and the visible icon); its
        // timing includes any retries above.
        trace.step("tray icon");

        // `TIMER_CHECK` lets a run check without a menu ever opening (start, menu open and this
        // timer share `updates::check_interval_ms()`). `SetTimer` with `TIMERPROC = None` posts
        // `WM_TIMER` to this window, so `GetMessageW` wakes without polling. `TIMER_DUE` (1 s) is
        // armed only while an install is owed (`AWAITING_INSTALL`) — GOTCHA: a portable run can
        // leave `AWAITING_INSTALL` set with no worker (`src/app/updates.rs::start_the_install`
        // returns before clearing it), so `TIMER_DUE` stays armed.
        let _ = SetTimer(hwnd, TIMER_CHECK, updates::check_interval_ms(), None);

        // Take any install the start's own check left owed before the first timer tick: run
        // `updates::settle_the_owed_install()` once, then arm `TIMER_DUE` iff still owed.
        updates::settle_the_owed_install();
        if updates::awaiting_install() {
            let _ = SetTimer(hwnd, TIMER_DUE, DUE_TICK_MS, None);
        }

        // Message loop: blocks in `GetMessageW` (no polling — every wake is a message: icon clicks,
        // menu commands, `TaskbarCreated`, power/display changes, posted `WM_TRAY_*`). Exits when
        // `GetMessageW` returns `<= 0` (`WM_QUIT`/error) or `RUNNING` is false; after it returns,
        // `src/main.rs::main` clears `RUNNING` and wakes the other loops/threads.
        let mut msg = MSG::default();
        while RUNNING.load(Ordering::SeqCst) {
            // CONTRACT: `GetMessageW` returns 0 on `WM_QUIT` and -1 (empty `MSG`) on error; neither
            // is a message to dispatch. `RUNNING = false` makes the outer loop exit too.
            if GetMessageW(&mut msg, None, 0, 0).0 <= 0 {
                RUNNING.store(false, Ordering::SeqCst);
                break;
            }

            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }

        // Idempotent: `WM_DESTROY` may already have removed the icon.
        remove_tray_icon(hwnd);
    }
}
