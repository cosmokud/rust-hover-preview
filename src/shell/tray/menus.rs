//! Tray popup menu: builds the root popup and every submenu from one `AppConfig` snapshot
//! per open (`populate_context_menu`), in root display order.
//!
//! Value rows mark the current choice with a check or radio mark; rows whose label carries a
//! default mark derive it from the `DEFAULT_*` constant passed in (`submenus::default_label`),
//! not from typed text, so a moved default moves the mark.
//!
//! Shared submenu builders and label helpers: `src/shell/tray/submenus.rs`. Click handlers:
//! `src/shell/tray/commands.rs` (`commands/{setters,toggles,restore}.rs`), dispatched from the
//! `WM_COMMAND` arm in `src/shell/tray/event_loop.rs`.

use super::ids::{
    ANIMATED_WEBP_BUDGET_CHOICES_MB, BACKGROUND_CHOICES, DDS_BACKGROUND_CHOICES,
    DECODE_BUDGET_CHOICES_GB, DISK_CACHE_SIZE_CHOICES_MB, FONT_SIZE_CHOICES,
    HTML_BACKGROUND_CHOICES, ID_TRAY_ANIMATED_SCALE_BASE, ID_TRAY_ANIMATED_WEBP_BUDGET_BASE,
    ID_TRAY_ARKE_PREVIEWS, ID_TRAY_AUDIO_LOOP, ID_TRAY_AUDIO_SCALE_BASE, ID_TRAY_AUDIO_SHUFFLE,
    ID_TRAY_AUDIO_VOLUME_BASE, ID_TRAY_AVOID_BASE, ID_TRAY_BROWSE_DIALOG_PREVIEW_ENABLED,
    ID_TRAY_BYPASS_PLACEMENT, ID_TRAY_CHECK_UPDATES, ID_TRAY_CUSTOM_PREVIEW_EDIT,
    ID_TRAY_CUSTOM_PREVIEW_ENABLE, ID_TRAY_DDS_BACKGROUND_BASE, ID_TRAY_DECODE_BUDGET_BASE,
    ID_TRAY_DELAY_BASE, ID_TRAY_DESIGN_BACKGROUND_BASE, ID_TRAY_DESIGN_SCALE_BASE,
    ID_TRAY_DOCUMENT_CACHE_BASE, ID_TRAY_DOCUMENT_SCALE_BASE, ID_TRAY_EBOOK_SCALE_BASE,
    ID_TRAY_ELEVATE_HAND_OFFS, ID_TRAY_ENABLE, ID_TRAY_ENGINE_IDLE_BASE,
    ID_TRAY_EVERYTHING_PREVIEWS, ID_TRAY_EXIT, ID_TRAY_F3D_IDLE_BASE, ID_TRAY_FONT_BACKGROUND_BASE,
    ID_TRAY_FONT_SCALE_BASE, ID_TRAY_GENERAL_DISK_CACHE_BASE, ID_TRAY_GPUI_APP_PREVIEWS,
    ID_TRAY_HTML_BACKGROUND_BASE, ID_TRAY_IMAGE_BACKGROUND_BASE, ID_TRAY_IMAGE_CACHE_BASE,
    ID_TRAY_IMAGE_DISK_CACHE_BASE, ID_TRAY_IMAGE_SHUFFLE, ID_TRAY_LANGUAGE_BASE,
    ID_TRAY_LANGUAGE_MERGE, ID_TRAY_LANGUAGE_OPEN_FOLDER, ID_TRAY_LANGUAGE_SYSTEM,
    ID_TRAY_LANGUAGE_USE_BUILTIN, ID_TRAY_MARKDOWN_RENDERED, ID_TRAY_MARKDOWN_SOURCE,
    ID_TRAY_MODEL_SCALE_BASE, ID_TRAY_MPV_IDLE_BASE, ID_TRAY_NORMALIZE_VIDEO_VOLUME,
    ID_TRAY_NORMALIZE_VOLUME, ID_TRAY_OPEN_CONFIG, ID_TRAY_OTHERS_CACHE_BASE,
    ID_TRAY_PDF_AUTOFOCUS, ID_TRAY_PDF_FULL_MODE, ID_TRAY_PIN_ALWAYS_ON_TOP,
    ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW, ID_TRAY_PIN_MINIMIZE_BUBBLE,
    ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
    ID_TRAY_PIN_MODE_AUDIO_END_OF_FILE_BASE, ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN,
    ID_TRAY_PIN_MODE_VIDEO_END_OF_FILE_BASE, ID_TRAY_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP,
    ID_TRAY_PIN_OUT_OF_FOCUS_CLOSE, ID_TRAY_PIN_OUT_OF_FOCUS_NOTHING, ID_TRAY_PIN_PAUSE_AUDIO,
    ID_TRAY_PIN_PAUSE_VIDEO, ID_TRAY_PIN_RESTORE, ID_TRAY_PIN_SCALING_UNTIL_RESIZED,
    ID_TRAY_PIN_SCALING_USE_SETTINGS, ID_TRAY_PIN_UPDATE, ID_TRAY_PIN_UPDATE_HOVER,
    ID_TRAY_PIN_UPDATE_TOP, ID_TRAY_POSITION_BEST, ID_TRAY_POSITION_FOLLOW,
    ID_TRAY_PREVIEW_MODE_BOTH, ID_TRAY_PREVIEW_MODE_HOVER, ID_TRAY_PREVIEW_MODE_PIN,
    ID_TRAY_PREVIEW_MODE_PROMOTION, ID_TRAY_PRIORITIZE_KEYBOARD, ID_TRAY_Q_DIR_PREVIEWS,
    ID_TRAY_REHOVER_DELAY_BASE, ID_TRAY_REMEMBER_VIDEO_VOLUME, ID_TRAY_REMEMBER_VOLUME,
    ID_TRAY_RENDER_HTML, ID_TRAY_RESET_LISTS, ID_TRAY_RESET_SETTINGS, ID_TRAY_RESPECT_AWAY_TIMER,
    ID_TRAY_RUN_AS_ADMINISTRATOR, ID_TRAY_RUSTYFILES_PREVIEWS, ID_TRAY_SCALE_BASE,
    ID_TRAY_SETTLING_DELAY_BASE, ID_TRAY_SILENT_AUTO_UPDATE, ID_TRAY_SOLO_PIN_MODE,
    ID_TRAY_STARTUP, ID_TRAY_TEXT_DONT_PREVIEW_SECRETS, ID_TRAY_TEXT_SCALE_BASE,
    ID_TRAY_TEXT_SHOW_EXTENSIONLESS, ID_TRAY_THEME_CUSTOM_BASE, ID_TRAY_THEME_DARK,
    ID_TRAY_THEME_LIGHT, ID_TRAY_TICK_BASE, ID_TRAY_TOGGLE_KEY_BOTH, ID_TRAY_TOGGLE_KEY_HOVER,
    ID_TRAY_TOGGLE_KEY_PIN, ID_TRAY_TRIGGER_AFFECT_PIN, ID_TRAY_TRIGGER_DISABLE,
    ID_TRAY_TRIGGER_ENABLE, ID_TRAY_TRIGGER_ENABLED, ID_TRAY_TYPE_ARCHIVES, ID_TRAY_TYPE_AUDIO,
    ID_TRAY_TYPE_DESIGN, ID_TRAY_TYPE_DOCUMENT, ID_TRAY_TYPE_EBOOK, ID_TRAY_TYPE_FONTS,
    ID_TRAY_TYPE_IMAGES, ID_TRAY_TYPE_MODELS, ID_TRAY_TYPE_TEXT, ID_TRAY_TYPE_VECTOR,
    ID_TRAY_TYPE_VIDEOS, ID_TRAY_UPDATE, ID_TRAY_VECTOR_BACKGROUND_BASE, ID_TRAY_VECTOR_SCALE_BASE,
    ID_TRAY_VIDEO_HW_ACCEL, ID_TRAY_VIDEO_LOOP, ID_TRAY_VIDEO_SCALE_BASE, ID_TRAY_VIDEO_SHUFFLE,
    ID_TRAY_VIDEO_SUBTITLES, ID_TRAY_VIDEO_VOLUME_BASE, ID_TRAY_WEBVIEW_IDLE_BASE,
    ID_TRAY_WEBVIEW_PDF_IDLE_BASE, ID_TRAY_ZOOM_BACKGROUND_BASE, IMAGE_CACHE_SIZE_CHOICES_MB,
    MAX_TRAY_CUSTOM_THEMES, MAX_TRAY_LANGUAGES, OTHERS_CACHE_SIZE_CHOICES_MB, TRAY_CUSTOM_THEMES,
    TRAY_LANGUAGES, ZOOM_BACKGROUND_CHOICES,
};
use super::submenus::{
    animated_webp_budget_label, append_afk_timer_menu, append_audio_scale_menu, append_avoid_menu,
    append_background_menu, append_bitmap_scale_menu, append_codecs_menu,
    append_document_scale_menu, append_engine_idle_menu, append_information_menu,
    append_labeled_item, append_loop_item, append_metadata_menu, append_office_engine_menu,
    append_pin_mode_menu, append_pin_nav_menu, append_pin_qol_menu, append_pin_seek_menu_renamed,
    append_pin_shortcuts_menu, append_playlist_menu, append_seek_menu_renamed, append_shuffle_item,
    append_tick_menu, append_translated_submenu, append_video_engine_menu, cache_size_label,
    decode_budget_label, default_label, enable_preview_label, pin_minimize_label,
    pin_only_mode_label, pin_out_of_focus_label, pin_scaling_label, pin_update_label,
    preview_mode_label, remember_volume_label, system_menu_label, timing_delay_menu,
    toggle_key_menu_label, toggle_key_target_label, update_available_label, MenuGuard,
    MF_RADIOCHECK,
};

use crate::app::seam::{send_preview, PreviewMessage};
use crate::app::updates;
use crate::config::config::{
    sanitize_animated_webp_budget_mb, sanitize_decode_budget_gb, sanitize_others_cache_mb,
    sanitize_text_font_scale_percent, InfoPanelStyle, MarkdownMode, PinMinimizeTo, PinOutOfFocus,
    PinScalingMode, PreviewMode, PreviewType, TextTheme, ToggleKeyTarget, TriggerKeyMode,
    VideoEngine, DEFAULT_ANIMATED_SCALE, DEFAULT_AUDIO_LOOP, DEFAULT_AUDIO_SCALE,
    DEFAULT_AUDIO_VOLUME, DEFAULT_DDS_BACKGROUND, DEFAULT_DESIGN_BACKGROUND, DEFAULT_DESIGN_SCALE,
    DEFAULT_DOCUMENT_CACHE_MB, DEFAULT_DOCUMENT_SCALE, DEFAULT_EBOOK_SCALE, DEFAULT_FOLLOW_CURSOR,
    DEFAULT_FONT_BACKGROUND, DEFAULT_FONT_SCALE, DEFAULT_GENERAL_DISK_CACHE_MB,
    DEFAULT_HOVER_DELAY_MS, DEFAULT_HTML_BACKGROUND, DEFAULT_IMAGE_BACKGROUND,
    DEFAULT_IMAGE_CACHE_MB, DEFAULT_IMAGE_DISK_CACHE_MB, DEFAULT_MODEL_SCALE,
    DEFAULT_OTHERS_CACHE_MB, DEFAULT_PDF_AUTOFOCUS, DEFAULT_PDF_FULL_MODE,
    DEFAULT_PIN_MODE_AUDIO_END_OF_FILE, DEFAULT_PIN_MODE_AUDIO_SHUFFLE,
    DEFAULT_PIN_MODE_IMAGE_SHUFFLE, DEFAULT_PIN_MODE_VIDEO_END_OF_FILE,
    DEFAULT_PIN_MODE_VIDEO_SHUFFLE, DEFAULT_PREVIEW_SCALE, DEFAULT_SAME_FILE_REHOVER_DELAY_MS,
    DEFAULT_SETTLING_DELAY_MS, DEFAULT_TEXT_SCALE, DEFAULT_VECTOR_BACKGROUND, DEFAULT_VECTOR_SCALE,
    DEFAULT_VIDEO_LOOP, DEFAULT_VIDEO_SCALE, DEFAULT_VIDEO_VOLUME, DEFAULT_ZOOM_BACKGROUND,
    VOLUME_CHOICES,
};
use crate::config::theme_files;
use crate::engines::webview_preview;
use crate::formats::codecs::{self, refresh as refresh_codecs};
use crate::text::text_theme;
use crate::{app::startup, CONFIG};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CheckMenuRadioItem, GetCursorPos, SetForegroundWindow, TrackPopupMenu, HMENU,
    MF_BYCOMMAND, MF_CHECKED, MF_ENABLED, MF_GRAYED, MF_SEPARATOR, MF_STRING, MF_UNCHECKED,
    TPM_BOTTOMALIGN, TPM_LEFTALIGN,
};

struct MenuOpenGuard;

impl Drop for MenuOpenGuard {
    fn drop(&mut self) {
        updates::note_a_menu_is_open(false);
    }
}

pub(super) unsafe fn show_context_menu(hwnd: HWND) {
    let _ = try_show_context_menu(hwnd);
}

unsafe fn try_show_context_menu(hwnd: HWND) -> Option<()> {
    let root_menu_guard = MenuGuard::new()?;
    let menu = root_menu_guard.handle();
    // Mark the menu open until `TrackPopupMenu` returns; `open_guard` drops before
    // `root_menu_guard` destroys the menu. Silent installs are gated on
    // `src/app/updates.rs::the_app_is_idle` (reads this flag), and a menu is answered on the tray
    // thread the install would end.
    updates::note_a_menu_is_open(true);
    let open_guard = MenuOpenGuard;

    // Reconcile startup machine state with `config.ini` before snapshotting: honors
    // `run_at_startup=true` (repairs removed/disabled/other-copy entries via `enable_startup`),
    // syncs the exe `RUNASADMIN` mark to `run_as_administrator`, and writes the machine's actual
    // state back into config (saves `config.ini` if changed), so the reload below sees corrected
    // values. Cost: `machine()` reads the `Run` value, `StartupApproved` flag and command line plus
    // `task::facts()`; see `src/app/startup.rs::honour_the_configuration`.
    crate::app::startup::honour_the_configuration();

    // Drop the `CONFIG` lock before publishing: `TrayVolume` processing on the preview loop locks
    // `CONFIG` again (`tray_volume_moved`). A half equal to the last value this process saved is
    // kept at the in-hand value and reported unchanged
    // (`src/config/config/settings_io.rs::reload_from_disk_keeping_our_own_levels`).
    let (changed, snap) = {
        let mut config = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
        let changed = config.reload_from_disk_keeping_our_own_levels();
        (changed, config.clone())
    };

    // Publish only halves changed on disk (hand edit); an unchanged half is left alone so a menu
    // open does not re-push a level onto a pin. A changed half reaches a pin playing that kind via
    // `tray_volume_moved` (ignored while its knob is dragged). `changed` is
    // `(video_changed, audio_changed)`.
    if changed.0 {
        send_preview(PreviewMessage::TrayVolume { audio: false });
    }
    if changed.1 {
        send_preview(PreviewMessage::TrayVolume { audio: true });
    }

    updates::request_check();

    populate_context_menu(menu, &snap)?;

    let mut pt = windows::Win32::Foundation::POINT::default();
    let _ = GetCursorPos(&mut pt);

    let _ = SetForegroundWindow(hwnd).ok();
    let _ = TrackPopupMenu(
        menu,
        TPM_LEFTALIGN | TPM_BOTTOMALIGN,
        pt.x,
        pt.y,
        0,
        hwnd,
        None,
    )
    .ok();
    drop(open_guard);
    drop(root_menu_guard);
    Some(())
}

/// Build the tray popup menu from one `AppConfig` snapshot; `CONFIG` is not held across the
/// build (availability probes such as `codecs::mpv_available` / `normalize_available` lock it
/// transiently).
pub(super) unsafe fn populate_context_menu(
    menu: HMENU,
    snap: &crate::config::config::AppConfig,
) -> Option<()> {
    // Apply the snapshot language before labels are built; `sync_to` is a no-op when unchanged
    // and rebuilds the table when `config.ini` was hand-edited (`src/lang/mod.rs::sync_to`).
    crate::lang::sync_to(&snap.language);

    // Enable Preview: toggle-key switch state (`toggle_key_switch_is_on`); label names the
    // toggle key (`src/shell/tray/submenus.rs::enable_preview_label`).
    let enable_preview_checked = snap.toggle_key_switch_is_on();
    let toggle_key = snap.toggle_key.as_str();
    let enable_flags = MF_STRING
        | if enable_preview_checked {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };
    append_labeled_item(
        menu,
        enable_flags,
        ID_TRAY_ENABLE,
        &enable_preview_label(toggle_key),
    );

    // Preview Mode submenu (attached to root below Pin Mode): the first gate (`preview_mode`),
    // four radio answers — Both (default), Hover Preview + Promotion, Hover Preview Only,
    // Pin Mode Only (`pin_only_mode_label` adds the pin key). Then a separator and the Trigger
    // Key and Toggle Key submenus, which gate previews under the mode.
    let preview_mode = snap.preview_mode;
    let preview_mode_menu_guard = MenuGuard::new()?;
    let preview_mode_menu = preview_mode_menu_guard.handle();
    append_labeled_item(
        preview_mode_menu,
        MF_STRING,
        ID_TRAY_PREVIEW_MODE_BOTH,
        &preview_mode_label(PreviewMode::Both),
    );
    append_labeled_item(
        preview_mode_menu,
        MF_STRING,
        ID_TRAY_PREVIEW_MODE_PROMOTION,
        &preview_mode_label(PreviewMode::HoverPromotion),
    );
    append_labeled_item(
        preview_mode_menu,
        MF_STRING,
        ID_TRAY_PREVIEW_MODE_HOVER,
        &preview_mode_label(PreviewMode::HoverOnly),
    );
    append_labeled_item(
        preview_mode_menu,
        MF_STRING,
        ID_TRAY_PREVIEW_MODE_PIN,
        &pin_only_mode_label(&snap.pin_key),
    );
    let _ = CheckMenuRadioItem(
        preview_mode_menu,
        ID_TRAY_PREVIEW_MODE_BOTH as u32,
        ID_TRAY_PREVIEW_MODE_PIN as u32,
        match preview_mode {
            PreviewMode::Both => ID_TRAY_PREVIEW_MODE_BOTH as u32,
            PreviewMode::HoverPromotion => ID_TRAY_PREVIEW_MODE_PROMOTION as u32,
            PreviewMode::HoverOnly => ID_TRAY_PREVIEW_MODE_HOVER as u32,
            PreviewMode::PinOnly => ID_TRAY_PREVIEW_MODE_PIN as u32,
        },
        MF_BYCOMMAND.0,
    );
    let _ = AppendMenuW(preview_mode_menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Trigger Key submenu (attached to Preview Mode): Enable Trigger Key (`trigger_key_enabled`,
    // default true), Affect Pin Mode (`trigger_key_affect_pin_mode`, default false), separator,
    // Hold to Disable Preview (default) / Hold to Enable Preview radios (`trigger_key_mode`).
    // Submenu title names the key (`tray.trigger_key`).
    let trigger_key = snap.trigger_key.as_str();
    let trigger_key_mode = snap.trigger_key_mode;
    let trigger_key_enabled = snap.trigger_key_enabled;
    let trigger_menu_guard = MenuGuard::new()?;
    let trigger_menu = trigger_menu_guard.handle();

    let mut trigger_key_chars = trigger_key.chars();
    let trigger_key_display = match trigger_key_chars.next() {
        Some(first) => first.to_uppercase().collect::<String>() + trigger_key_chars.as_str(),
        None => trigger_key.to_string(),
    };
    let trigger_label = crate::lang::trf!("tray.trigger_key", key => trigger_key_display);

    // Trigger-key switch (`trigger_key_enabled`): off binds nothing, whatever the mode says.
    append_labeled_item(
        trigger_menu,
        MF_STRING
            | if trigger_key_enabled {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_TRIGGER_ENABLED,
        &crate::lang::tr!("tray.trigger_enabled"),
    );

    // Whether holding the trigger key also reaches pins in `Disable` mode; default false. Off:
    // while a pin is up (expanded or bubble) the hook ignores the trigger key; no effect in
    // `Enable` mode (`src/shell/explorer_hook/main_loop.rs`).
    let trigger_key_affect_pin_mode = snap.trigger_key_affect_pin_mode;
    append_labeled_item(
        trigger_menu,
        MF_STRING
            | if trigger_key_affect_pin_mode {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_TRIGGER_AFFECT_PIN,
        &crate::lang::tr!("tray.trigger_affect_pin_mode"),
    );
    let _ = AppendMenuW(trigger_menu, MF_SEPARATOR, 0, PCWSTR::null());

    append_labeled_item(
        trigger_menu,
        MF_STRING,
        ID_TRAY_TRIGGER_DISABLE,
        &crate::lang::tr!("tray.trigger_hold_disable"),
    );
    append_labeled_item(
        trigger_menu,
        MF_STRING,
        ID_TRAY_TRIGGER_ENABLE,
        &crate::lang::tr!("tray.trigger_hold_enable"),
    );
    let _ = CheckMenuRadioItem(
        trigger_menu,
        ID_TRAY_TRIGGER_DISABLE as u32,
        ID_TRAY_TRIGGER_ENABLE as u32,
        match trigger_key_mode {
            TriggerKeyMode::Disable => ID_TRAY_TRIGGER_DISABLE as u32,
            TriggerKeyMode::Enable => ID_TRAY_TRIGGER_ENABLE as u32,
        },
        MF_BYCOMMAND.0,
    );

    let _ = append_translated_submenu(
        preview_mode_menu,
        MF_STRING,
        trigger_menu_guard,
        &trigger_label,
    );

    // Toggle Key submenu: what one press flips under the mode — both gates
    // (`ToggleKeyTarget::Both`), hover gate (`HoverOnly`, default target), or pin gate (`PinOnly`);
    // one radio in force. Greyed outside `Both` mode: the single standing gate flips regardless
    // (`toggle_key_target_in_effect`, `src/shell/tray/commands/toggles.rs::toggle_by_the_toggle_key`).
    // In `HoverPromotion` the hover gate flips: a standing/detached pin is untouched, and no new
    // hover means no promotion until the key turns the gate back on.
    let toggle_key_target = snap.toggle_key_target;
    let toggle_menu_guard = MenuGuard::new()?;
    let toggle_menu = toggle_menu_guard.handle();
    append_labeled_item(
        toggle_menu,
        MF_STRING,
        ID_TRAY_TOGGLE_KEY_BOTH,
        &toggle_key_target_label(ToggleKeyTarget::Both),
    );
    append_labeled_item(
        toggle_menu,
        MF_STRING,
        ID_TRAY_TOGGLE_KEY_HOVER,
        &toggle_key_target_label(ToggleKeyTarget::HoverOnly),
    );
    append_labeled_item(
        toggle_menu,
        MF_STRING,
        ID_TRAY_TOGGLE_KEY_PIN,
        &toggle_key_target_label(ToggleKeyTarget::PinOnly),
    );
    let _ = CheckMenuRadioItem(
        toggle_menu,
        ID_TRAY_TOGGLE_KEY_BOTH as u32,
        ID_TRAY_TOGGLE_KEY_PIN as u32,
        match toggle_key_target {
            ToggleKeyTarget::Both => ID_TRAY_TOGGLE_KEY_BOTH as u32,
            ToggleKeyTarget::HoverOnly => ID_TRAY_TOGGLE_KEY_HOVER as u32,
            ToggleKeyTarget::PinOnly => ID_TRAY_TOGGLE_KEY_PIN as u32,
        },
        MF_BYCOMMAND.0,
    );
    let toggle_label = toggle_key_menu_label(toggle_key);
    let toggle_flags = MF_STRING
        | if preview_mode == PreviewMode::Both {
            MF_ENABLED
        } else {
            MF_GRAYED
        };
    let _ = append_translated_submenu(
        preview_mode_menu,
        toggle_flags,
        toggle_menu_guard,
        &toggle_label,
    );

    // Pin Mode submenu (attached to root above Preview Mode): pin-window behavior — Always on
    // Top, Shortcuts, Out of Focus, Update Preview, Scaling, Navigation, Minimize, QoL. No enable
    // row here: whether a pin may be taken up is `preview_mode` plus the toggle-key gate
    // (`pin_enabled`, `ToggleKeyTarget`).
    let pin_always_on_top = snap.pin_always_on_top;
    let pin_always_on_top_affect_detached_window = snap.pin_always_on_top_affect_detached_window;
    let pin_minimize_to = snap.pin_minimize_to;
    let pin_out_of_focus = snap.pin_out_of_focus;
    let pin_out_of_focus_affect_always_on_top = snap.pin_out_of_focus_affect_always_on_top;
    let pin_scaling_mode = snap.pin_scaling_mode;
    let pin_update = snap.pin_update_enabled;
    let pin_update_on_hover = snap.pin_update_on_hover;
    let pin_update_move_to_top = snap.pin_update_move_to_top;
    let pin_nav_image = snap.pin_nav_image;
    let pin_nav_video = snap.pin_nav_video;
    let pin_nav_audio = snap.pin_nav_audio;
    let pin_nav_others = snap.pin_nav_others;
    let pin_shortcuts_mode = snap.pin_shortcuts_mode_in_force();
    let pin_shortcuts_global_mode_affect_always_on_top =
        snap.pin_shortcuts_global_mode_affect_always_on_top;
    let pin_shortcuts_prioritize = snap.pin_shortcuts_prioritize;
    let pin_menu_guard = MenuGuard::new()?;
    let pin_menu = pin_menu_guard.handle();
    // Always on Top submenu: `Enable` (`pin_always_on_top`, default true), separator, `Shared
    // Across Windows` (`pin_always_on_top_affect_detached_window`, default false — off, a
    // detached window keeps the answer it was detached with; see
    // `src/ui/preview_window/pin_lifecycle.rs::pin_always_on_top_for`).
    let always_on_top_guard = MenuGuard::new()?;
    let always_on_top_menu = always_on_top_guard.handle();
    append_labeled_item(
        always_on_top_menu,
        MF_STRING
            | if pin_always_on_top {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_PIN_ALWAYS_ON_TOP,
        &crate::lang::tr!("tray.pin_always_on_top.enable"),
    );
    let _ = unsafe { AppendMenuW(always_on_top_menu, MF_SEPARATOR, 0, PCWSTR::null()) };
    append_labeled_item(
        always_on_top_menu,
        MF_STRING
            | if pin_always_on_top_affect_detached_window {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW,
        &crate::lang::tr!("tray.affect_detached_window"),
    );
    let _ = append_translated_submenu(
        pin_menu,
        MF_STRING,
        always_on_top_guard,
        &crate::lang::tr!("tray.pin_always_on_top"),
    );

    // Shortcuts submenu below Always on Top, above Out of Focus: three reach radios (`Global
    // Mode`, `Explorer Only`, `In-Focus Only` — default), separator, `Prioritize Shortcuts`
    // (default false: off keeps a file's own Space; on makes the pin key win and disables
    // conflicting shortcuts), then `Affect Always On Top` (default true). Label includes the pin
    // key like `Pin Mode Only` (`src/shell/tray/submenus.rs::pin_shortcuts_menu_label`).
    append_pin_shortcuts_menu(
        pin_menu,
        pin_shortcuts_mode,
        pin_shortcuts_global_mode_affect_always_on_top,
        pin_shortcuts_prioritize,
        &snap.pin_key,
    );

    // Out of Focus submenu: `Nothing` (default) or `Close` radios (`PinOutOfFocus`), separator,
    // `Affect Always On Top` (`pin_out_of_focus_affect_always_on_top`, default false; greyed
    // unless `Close` is chosen). Close fires on focus loss after holding focus or on an outside
    // press; collapsed bubbles and detached windows are never closed
    // (`src/ui/preview_window/pin_lifecycle.rs::a_pin_may_close_out_of_focus`).
    let out_of_focus_menu_guard = MenuGuard::new()?;
    let out_of_focus_menu = out_of_focus_menu_guard.handle();
    let out_of_focus_flag = |candidate: PinOutOfFocus| {
        MF_STRING
            | if pin_out_of_focus == candidate {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            }
    };
    append_labeled_item(
        out_of_focus_menu,
        out_of_focus_flag(PinOutOfFocus::Nothing),
        ID_TRAY_PIN_OUT_OF_FOCUS_NOTHING,
        &pin_out_of_focus_label(PinOutOfFocus::Nothing),
    );
    append_labeled_item(
        out_of_focus_menu,
        out_of_focus_flag(PinOutOfFocus::Close),
        ID_TRAY_PIN_OUT_OF_FOCUS_CLOSE,
        &pin_out_of_focus_label(PinOutOfFocus::Close),
    );
    let _ = AppendMenuW(out_of_focus_menu, MF_SEPARATOR, 0, PCWSTR::null());
    let mut out_of_focus_affect_flags = MF_STRING
        | if pin_out_of_focus_affect_always_on_top {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };
    if pin_out_of_focus != PinOutOfFocus::Close {
        out_of_focus_affect_flags |= MF_GRAYED;
    }
    append_labeled_item(
        out_of_focus_menu,
        out_of_focus_affect_flags,
        ID_TRAY_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP,
        &crate::lang::tr!("tray.affect_always_on_top"),
    );
    let _ = append_translated_submenu(
        pin_menu,
        MF_STRING,
        out_of_focus_menu_guard,
        &crate::lang::tr!("tray.out_of_focus"),
    );

    // Update Preview submenu: main switch `Follow Selection` (`pin_update_enabled`, default
    // true) — whether a clicked or keyboard-selected file replaces the pin's file; separator;
    // `Move to Top` (`pin_update_move_to_top`, default true — raise a non-always-on-top pin in
    // front without taking the keyboard); `On Hover` (`pin_update_on_hover`, default false —
    // pointer hover also updates it). Both sub-rows are greyed while the main switch is off.
    let update_menu_guard = MenuGuard::new()?;
    let update_menu = update_menu_guard.handle();
    append_labeled_item(
        update_menu,
        MF_STRING | if pin_update { MF_CHECKED } else { MF_UNCHECKED },
        ID_TRAY_PIN_UPDATE,
        &pin_update_label(),
    );
    // Separator: main switch above; its two dependent rows below.
    let _ = AppendMenuW(update_menu, MF_SEPARATOR, 0, PCWSTR::null());
    // `Move to Top` first, then `On Hover`; insertion order is display order.
    let mut move_to_top_flags = MF_STRING
        | if pin_update_move_to_top {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };
    if !pin_update {
        move_to_top_flags |= MF_GRAYED;
    }
    append_labeled_item(
        update_menu,
        move_to_top_flags,
        ID_TRAY_PIN_UPDATE_TOP,
        &crate::lang::tr!("tray.pin_update_move_to_top"),
    );
    let mut hover_flags = MF_STRING
        | if pin_update_on_hover {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };
    if !pin_update {
        hover_flags |= MF_GRAYED;
    }
    append_labeled_item(
        update_menu,
        hover_flags,
        ID_TRAY_PIN_UPDATE_HOVER,
        &crate::lang::tr!("tray.pin_update_on_hover"),
    );
    let _ = append_translated_submenu(
        pin_menu,
        MF_STRING,
        update_menu_guard,
        &crate::lang::tr!("tray.pin_update"),
    );

    let scaling_menu_guard = MenuGuard::new()?;
    let scaling_menu = scaling_menu_guard.handle();
    let scaling_flag = |candidate: PinScalingMode| {
        MF_STRING
            | if pin_scaling_mode == candidate {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            }
    };
    append_labeled_item(
        scaling_menu,
        scaling_flag(PinScalingMode::UntilResized),
        ID_TRAY_PIN_SCALING_UNTIL_RESIZED,
        &pin_scaling_label(PinScalingMode::UntilResized),
    );
    append_labeled_item(
        scaling_menu,
        scaling_flag(PinScalingMode::UseScalingSettings),
        ID_TRAY_PIN_SCALING_USE_SETTINGS,
        &pin_scaling_label(PinScalingMode::UseScalingSettings),
    );
    let _ = append_translated_submenu(
        pin_menu,
        MF_STRING,
        scaling_menu_guard,
        &crate::lang::tr!("tray.scaling"),
    );

    // Navigation submenu: four anchors in menu order — Image, Video, Audio, Others — each with
    // an `All Files` / `Same Category` radio (`PinNavFileTypes`; defaults: Category for
    // Image/Video/Audio, All for Others). Walk anchors on the first file pinned; Audio is forced
    // to `Same Category` while its playlist band is open without changing the setting
    // (`src/ui/preview_window/pin_navigation.rs::nav_mode_for`).
    append_pin_nav_menu(
        pin_menu,
        pin_nav_image,
        pin_nav_video,
        pin_nav_audio,
        pin_nav_others,
    );

    // Minimize submenu: `PinMinimizeTo` — `To Bubble` (default, round desktop bubble) or `To
    // Taskbar` (app taskbar button) radios. Both collapse the pin and honor
    // `pin_pause_video` / `pin_pause_audio`. Pause on Minimize rows are not here: each lives
    // under `Preview Settings -> Video/Audio -> Pin Mode`
    // (`src/shell/tray/submenus.rs::append_pause_minimized_item`).
    let minimize_menu_guard = MenuGuard::new()?;
    let minimize_menu = minimize_menu_guard.handle();
    let minimize_flag = |candidate: PinMinimizeTo| {
        MF_STRING
            | if pin_minimize_to == candidate {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            }
    };
    append_labeled_item(
        minimize_menu,
        minimize_flag(PinMinimizeTo::Bubble),
        ID_TRAY_PIN_MINIMIZE_BUBBLE,
        &pin_minimize_label(PinMinimizeTo::Bubble),
    );
    append_labeled_item(
        minimize_menu,
        minimize_flag(PinMinimizeTo::Taskbar),
        ID_TRAY_PIN_MINIMIZE_TASKBAR,
        &pin_minimize_label(PinMinimizeTo::Taskbar),
    );
    let _ = append_translated_submenu(
        pin_menu,
        MF_STRING,
        minimize_menu_guard,
        &crate::lang::tr!("tray.minimize"),
    );

    // QoL submenu below Minimize: one row, `Plain Right Click Navigates`
    // (`pin_ctrl_right_click_menu`, default false): on, plain right-click navigates the body
    // (left ninth previous, right ninth next, middle toggle maximize) and `Ctrl`+right-click
    // opens the menu; caption, sound card, text/archive page, Full Mode PDF body and
    // seek/transport bars keep normal right-click
    // (`src/ui/preview_window/pin_menu.rs::pin_right_click_answer`).
    append_pin_qol_menu(pin_menu, snap.pin_ctrl_right_click_menu);

    // Root `Pin Mode` row names no key: the pin key is on `Preview Mode -> Pin Mode Only`
    // (`pin_only_mode_label`).
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        pin_menu_guard,
        &crate::lang::tr!("tray.pin_mode"),
    );

    // Attach Preview Mode after Pin Mode: root order is Pin Mode, Preview Mode, Preview Types.
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        preview_mode_menu_guard,
        &crate::lang::tr!("tray.preview_mode"),
    );

    // Preview Types submenu: one gate per `PreviewType` (`enabled_in`), all on by default. Off
    // only hides previews of the kind; extension lists and kind settings are kept, so turning it
    // back on restores them. Engine halves share the base kind's gate (`Magick` -> Images,
    // `Libre` -> Document, `Peazip` -> Archives, `Calibre` -> Ebook), so none has its own row.
    let kinds = [
        (PreviewType::Images, ID_TRAY_TYPE_IMAGES, "kind.image"),
        (PreviewType::Videos, ID_TRAY_TYPE_VIDEOS, "kind.video"),
        (PreviewType::Audio, ID_TRAY_TYPE_AUDIO, "kind.audio"),
        (PreviewType::Text, ID_TRAY_TYPE_TEXT, "kind.text"),
        (PreviewType::Ebook, ID_TRAY_TYPE_EBOOK, "kind.ebook"),
        (PreviewType::Archives, ID_TRAY_TYPE_ARCHIVES, "kind.archive"),
        (
            PreviewType::Document,
            ID_TRAY_TYPE_DOCUMENT,
            "kind.document",
        ),
        (PreviewType::Vector, ID_TRAY_TYPE_VECTOR, "kind.vector"),
        (PreviewType::Fonts, ID_TRAY_TYPE_FONTS, "kind.font"),
        (PreviewType::Design, ID_TRAY_TYPE_DESIGN, "kind.design"),
        (PreviewType::Models, ID_TRAY_TYPE_MODELS, "kind.3d"),
    ];
    let types_menu_guard = MenuGuard::new()?;
    let types_menu = types_menu_guard.handle();

    for (index, (kind, id, label)) in kinds.into_iter().enumerate() {
        // Separators at index 3 and 7: Images/Videos/Audio | Text/Ebook/Archives/Document/
        // Vector | Fonts/Design/3D (`kinds` order).
        if index == 3 || index == 7 {
            let _ = AppendMenuW(types_menu, MF_SEPARATOR, 0, PCWSTR::null());
        }

        let flags = MF_STRING
            | if kind.enabled_in(snap) {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            };
        append_labeled_item(
            types_menu,
            flags,
            id,
            &crate::lang::translate(crate::lang::checked(label)),
        );
    }

    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        types_menu_guard,
        &crate::lang::tr!("tray.preview_types"),
    );

    // Preview Settings submenu (attached below Preview Types): children in order — General
    // (preview-location switches), Image, Video, Audio, Text, Document. Only kinds with settings
    // beyond the Preview Types gate appear. Volume levels are not here: both kinds share root
    // `Volume` (`volume_menu`). For a pinned kind, Pause on Minimize, Shuffle, End of File, Seek
    // and Playlist live under that kind's `Pin Mode` (`src/shell/tray/submenus.rs::append_pin_mode_menu`).
    let video_volume = snap.video_volume;
    let audio_volume = snap.audio_volume;
    let audio_seek = snap.audio_seek;
    let pin_mode_audio_seek = snap.pin_mode_audio_seek;
    let video_loop = snap.video_loop;
    let audio_loop = snap.audio_loop;
    let video_shuffle = snap.pin_mode_video_shuffle;
    let audio_shuffle = snap.pin_mode_audio_shuffle;
    let image_shuffle = snap.pin_mode_image_shuffle;
    let pin_pause_video = snap.pin_pause_video;
    let pin_pause_audio = snap.pin_pause_audio;
    let pin_video_end_of_file = snap.pin_mode_video_end_of_file;
    let pin_audio_end_of_file = snap.pin_mode_audio_end_of_file;

    let preview_settings_guard = MenuGuard::new()?;
    let preview_settings = preview_settings_guard.handle();
    let append_levels = |levels: HMENU, current: u32, base: u16, default: u32| {
        // Largest first (`VOLUME_CHOICES` is ascending, iterated `.rev()`); id stays the table
        // index (`base + index`), so a click resolves through `VOLUME_CHOICES[index]` in
        // `src/shell/tray/commands/setters.rs::set_audio_volume` / `set_video_volume`.
        for (index, level) in VOLUME_CHOICES.iter().enumerate().rev() {
            let flags = MF_STRING
                | if current == *level {
                    MF_CHECKED | MF_RADIOCHECK
                } else {
                    MF_UNCHECKED
                };

            append_labeled_item(
                levels,
                flags,
                base + index as u16,
                &default_label(
                    &crate::lang::trf!("tray.percent", value => level.to_string()),
                    *level == default,
                ),
            );
        }
    };

    // Normalize (`normalize_video_volume` / `normalize_volume`, default false) measures a file's
    // loudness and brings it to one level before playback; volume is how loud this app plays it
    // (separate settings, `AppConfig::normalize_volume`). Remember Level (`remember_*_volume`,
    // default true) writes a pin knob's released level to the shared volume for later hovers.
    // Both halves offer both switches.
    let normalize_audio = snap.normalize_volume;
    let normalize_video = snap.normalize_video_volume;
    let remember_audio = snap.remember_audio_volume;
    let remember_video = snap.remember_video_volume;
    let video_subtitles = snap.video_subtitles;
    let video_engine = snap.video_engine;
    // Clear the between-hover player caches before asking `normalize_available()` (and before
    // `Components` below) so a newly installed FFmpeg/player is seen without a restart
    // (`src/formats/codecs.rs::refresh`; does not clear `PROBED_CODECS` / `MEDIA_FOUNDATION`).
    refresh_codecs();
    let normalize_available = codecs::normalize_available();

    // Two rows above the levels: `Normalize (Expensive)` (greyed when FFmpeg/ffplay is
    // unavailable — `codecs::normalize_available`) and `Remember Level` (never greyed: this
    // app's own knob, independent of FFmpeg).
    let append_switches =
        |levels: HMENU, normalize: bool, normalize_id: u16, remember: bool, remember_id: u16| {
            append_labeled_item(
                levels,
                MF_STRING
                    | if normalize && normalize_available {
                        MF_CHECKED
                    } else {
                        MF_UNCHECKED
                    }
                    | if normalize_available {
                        MF_UNCHECKED
                    } else {
                        // Without FFmpeg nothing can measure loudness or apply gain: show it
                        // greyed rather than as a click that does nothing.
                        MF_GRAYED
                    },
                normalize_id,
                &crate::lang::tr!("tray.normalize"),
            );
            append_labeled_item(
                levels,
                MF_STRING | if remember { MF_CHECKED } else { MF_UNCHECKED },
                remember_id,
                &remember_volume_label(),
            );
        };

    let video_levels_guard = MenuGuard::new()?;
    let video_levels = video_levels_guard.handle();
    append_switches(
        video_levels,
        normalize_video,
        ID_TRAY_NORMALIZE_VIDEO_VOLUME,
        remember_video,
        ID_TRAY_REMEMBER_VIDEO_VOLUME,
    );
    let _ = AppendMenuW(video_levels, MF_SEPARATOR, 0, PCWSTR::null());
    append_levels(
        video_levels,
        video_volume,
        ID_TRAY_VIDEO_VOLUME_BASE,
        DEFAULT_VIDEO_VOLUME,
    );

    let audio_levels_guard = MenuGuard::new()?;
    let audio_levels = audio_levels_guard.handle();
    append_switches(
        audio_levels,
        normalize_audio,
        ID_TRAY_NORMALIZE_VOLUME,
        remember_audio,
        ID_TRAY_REMEMBER_VOLUME,
    );
    let _ = AppendMenuW(audio_levels, MF_SEPARATOR, 0, PCWSTR::null());
    append_levels(
        audio_levels,
        audio_volume,
        ID_TRAY_AUDIO_VOLUME_BASE,
        DEFAULT_AUDIO_VOLUME,
    );

    // `Volume` submenu halves (attached at root below Background, above Performance): Video and
    // Audio submenus, each built by `append_switches` + separator + `append_levels`; one menu
    // because the level question is shared, while other kind rows stay under Preview Settings.
    let volume_menu_guard = MenuGuard::new()?;
    let volume_menu = volume_menu_guard.handle();
    let _ = append_translated_submenu(
        volume_menu,
        MF_STRING,
        video_levels_guard,
        &crate::lang::tr!("kind.video"),
    );
    let _ = append_translated_submenu(
        volume_menu,
        MF_STRING,
        audio_levels_guard,
        &crate::lang::tr!("kind.audio"),
    );

    // Image kind half (attached to Preview Settings before Video): Pin Mode submenu with
    // `Shuffle` (`pin_mode_image_shuffle`, default false) and `Zoom Background` (`zoom_background`,
    // default Black; choices Black/White/Checkerboard, no Transparent). Zoom Background fills the
    // band beside a pinned picture zoomed past its window and is read only for opaque pictures;
    // transparent pictures keep `Background -> Image`
    // (`src/ui/preview_window/pin_model.rs::pinned_band_backdrop`).
    let image_pin_mode_guard = MenuGuard::new()?;
    let image_pin_mode = image_pin_mode_guard.handle();
    append_shuffle_item(
        image_pin_mode,
        ID_TRAY_IMAGE_SHUFFLE,
        image_shuffle,
        DEFAULT_PIN_MODE_IMAGE_SHUFFLE,
    );
    let zoom_background = snap.zoom_background;
    append_background_menu(
        image_pin_mode,
        &crate::lang::tr!("tray.zoom_background"),
        ID_TRAY_ZOOM_BACKGROUND_BASE,
        &ZOOM_BACKGROUND_CHOICES,
        zoom_background,
        DEFAULT_ZOOM_BACKGROUND,
    );
    let image_menu_guard = MenuGuard::new()?;
    let image_menu = image_menu_guard.handle();
    let _ = append_translated_submenu(
        image_menu,
        MF_STRING,
        image_pin_mode_guard,
        &crate::lang::tr!("tray.pin_mode"),
    );
    // Apply Metadata submenu (`formats::metadata::Settings`): which metadata families are read,
    // listed on the details card and applied to pictures. Attached to Image after Pin Mode
    // because the card and the picture are the readers; EXIF defaults on, other five off.
    let metadata_settings = crate::formats::metadata::Settings {
        exif: snap.metadata_exif,
        iptc: snap.metadata_iptc,
        xmp: snap.metadata_xmp,
        c2pa: snap.metadata_c2pa,
        icc: snap.metadata_icc,
        maker_notes: snap.metadata_maker_notes,
    };
    append_metadata_menu(image_menu, metadata_settings);

    // General submenu (first child of Preview Settings): preview-location switches — browse
    // dialogs, Everything, Q-Dir, rustyfiles, Arke (all default true), separator, GPUI app
    // (default false). Not a kind gate: the same file previews depending on which listing shows
    // it.
    let browse_dialog_preview_enabled = snap.browse_dialog_preview_enabled;
    let everything_previews = snap.everything_previews;
    let q_dir_previews = snap.q_dir_previews;
    let rustyfiles_previews = snap.rustyfiles_previews;
    let arke_previews = snap.arke_previews;
    let gpui_app_previews = snap.gpui_app_previews;
    let general_guard = MenuGuard::new()?;
    let general = general_guard.handle();
    append_labeled_item(
        general,
        MF_STRING
            | if browse_dialog_preview_enabled {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_BROWSE_DIALOG_PREVIEW_ENABLED,
        &crate::lang::tr!("tray.general.browse_dialogs"),
    );
    // Everything results listing switch (`everything_previews`, default true).
    append_labeled_item(
        general,
        MF_STRING
            | if everything_previews {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_EVERYTHING_PREVIEWS,
        &crate::lang::tr!("tray.general.everything"),
    );
    // Q-Dir listing switch (`q_dir_previews`, default true): all four panes.
    append_labeled_item(
        general,
        MF_STRING
            | if q_dir_previews {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_Q_DIR_PREVIEWS,
        &crate::lang::tr!("tray.general.q_dir"),
    );
    // Named GPU-drawn file managers: rustyfiles and Arke (`rustyfiles_previews`,
    // `arke_previews`, both default true). Separator below sets the generic GPUI app catch-all
    // (`gpui_app_previews`, default false) apart from them.
    append_labeled_item(
        general,
        MF_STRING
            | if rustyfiles_previews {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_RUSTYFILES_PREVIEWS,
        &crate::lang::tr!("tray.general.rustyfiles"),
    );
    append_labeled_item(
        general,
        MF_STRING
            | if arke_previews {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_ARKE_PREVIEWS,
        &crate::lang::tr!("tray.general.arke"),
    );
    let _ = AppendMenuW(general, MF_SEPARATOR, 0, PCWSTR::null());
    append_labeled_item(
        general,
        MF_STRING
            | if gpui_app_previews {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_GPUI_APP_PREVIEWS,
        &crate::lang::tr!("tray.general.gpui_app"),
    );
    let _ = append_translated_submenu(
        preview_settings,
        MF_STRING,
        general_guard,
        &crate::lang::tr!("tray.general"),
    );

    let _ = append_translated_submenu(
        preview_settings,
        MF_STRING,
        image_menu_guard,
        &crate::lang::tr!("kind.image"),
    );

    // Video kind (Preview Settings order: General, Image, Video, Audio, Text, Document):
    // Subtitles, Loop (`video_loop`, default true), Pin Mode (Pause on Minimize default true,
    // Shuffle `pin_mode_video_shuffle` default false, End of File default Loop: Pause / Loop /
    // Jump).
    let video_preview_guard = MenuGuard::new()?;
    let video_preview = video_preview_guard.handle();
    // Subtitles row (`video_subtitles`, default false): probe and copy out embedded tracks (one
    // FFmpeg pass into `general_disk_cache_mb`; `0` disables extraction). Label depends on
    // whether mpv will play: `Subtitles (MPV)` for `VideoEngine::Mpv`, or `Best` with mpv
    // installed, else `Subtitles (Expensive)` (`subtitles_label`).
    append_labeled_item(
        video_preview,
        MF_STRING
            | if video_subtitles {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_VIDEO_SUBTITLES,
        &subtitles_label(video_engine, VideoEngine::Mpv.installed()),
    );
    append_loop_item(
        video_preview,
        ID_TRAY_VIDEO_LOOP,
        video_loop,
        DEFAULT_VIDEO_LOOP,
    );
    append_pin_mode_menu(
        video_preview,
        ID_TRAY_PIN_PAUSE_VIDEO,
        pin_pause_video,
        ID_TRAY_VIDEO_SHUFFLE,
        video_shuffle,
        DEFAULT_PIN_MODE_VIDEO_SHUFFLE,
        ID_TRAY_PIN_MODE_VIDEO_END_OF_FILE_BASE,
        pin_video_end_of_file,
        DEFAULT_PIN_MODE_VIDEO_END_OF_FILE,
    );
    let _ = append_translated_submenu(
        preview_settings,
        MF_STRING,
        video_preview_guard,
        &crate::lang::tr!("kind.video"),
    );

    // Audio kind: Loop (`audio_loop`, default true), hover `Seek` (`audio_seek`, default
    // Remember), Pin Mode (Pause on Minimize default true, Shuffle `pin_mode_audio_shuffle`
    // default false, End of File default Loop, pinned `Seek` `pin_mode_audio_seek` default Start,
    // Playlist submenu: Always Open Playlist default false, Camera Follows on Seek default true).
    // Pin Mode is listed after the hover rows so hover settings read first.
    let pin_camera_follows = snap.pin_mode_audio_camera_follows;
    let pin_playlist_always_open = snap.pin_mode_audio_playlist_always_open;
    let audio_preview_guard = MenuGuard::new()?;
    let audio_preview = audio_preview_guard.handle();
    append_loop_item(
        audio_preview,
        ID_TRAY_AUDIO_LOOP,
        audio_loop,
        DEFAULT_AUDIO_LOOP,
    );
    append_seek_menu_renamed(audio_preview, &crate::lang::tr!("tray.seek"), audio_seek);
    let audio_pin_mode = append_pin_mode_menu(
        audio_preview,
        ID_TRAY_PIN_PAUSE_AUDIO,
        pin_pause_audio,
        ID_TRAY_AUDIO_SHUFFLE,
        audio_shuffle,
        DEFAULT_PIN_MODE_AUDIO_SHUFFLE,
        ID_TRAY_PIN_MODE_AUDIO_END_OF_FILE_BASE,
        pin_audio_end_of_file,
        DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
    );
    if let Some(audio_pin_mode) = audio_pin_mode {
        append_pin_seek_menu_renamed(
            audio_pin_mode,
            &crate::lang::tr!("tray.seek"),
            pin_mode_audio_seek,
        );
        append_playlist_menu(
            audio_pin_mode,
            ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN,
            pin_playlist_always_open,
            ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
            pin_camera_follows,
        );
    }
    let _ = append_translated_submenu(
        preview_settings,
        MF_STRING,
        audio_preview_guard,
        &crate::lang::tr!("kind.audio"),
    );

    // Text submenu: Font Size, Markdown, Render HTML, Preview All Extensionless, Don't Preview
    // Secret Files. Interactive pinned-text behavior (selection/copy/find) is pin-side
    // (`src/ui/preview_window/text_selection.rs`, `text_find.rs`), not a tray setting.
    let text_menu_guard = MenuGuard::new()?;
    let text_menu = text_menu_guard.handle();

    let theme = snap.theme;

    // Re-read custom theme files on each menu open: the user may add or edit `.tmTheme` files
    // while running (`text_theme::refresh_custom`, `theme_files::names`), capped by
    // `MAX_TRAY_CUSTOM_THEMES`.
    text_theme::refresh_custom();
    let mut custom_themes = theme_files::names();
    custom_themes.truncate(MAX_TRAY_CUSTOM_THEMES);

    let theme_menu_guard = MenuGuard::new()?;
    let theme_menu = theme_menu_guard.handle();

    // An unreadable custom theme paints as the default, so mark the default (`Light`) while
    // `config.ini` keeps the missing name (`src/text/text_theme.rs::custom` returns `None`,
    // `loaded` falls back to the default).
    let marked = match theme {
        TextTheme::Custom(name) if text_theme::custom(name).is_none() => TextTheme::Light,
        theme => theme,
    };
    let theme_flag = |candidate: TextTheme| {
        MF_STRING
            | if marked == candidate {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            }
    };
    let _ = AppendMenuW(
        theme_menu,
        theme_flag(TextTheme::Light),
        ID_TRAY_THEME_LIGHT as usize,
        w!("Atom One Light"),
    );
    let _ = AppendMenuW(
        theme_menu,
        theme_flag(TextTheme::Dark),
        ID_TRAY_THEME_DARK as usize,
        w!("One Dark Pro"),
    );

    if !custom_themes.is_empty() {
        let _ = AppendMenuW(theme_menu, MF_SEPARATOR, 0, PCWSTR::null());
    }

    let mut listed = Vec::with_capacity(custom_themes.len());
    for (index, name) in custom_themes.iter().enumerate() {
        let theme = TextTheme::custom(name);
        // `&&` is how a menu item asks for a literal ampersand; a lone `&` underlines the next
        // character instead (`append_labeled_item` escapes built labels the same way).
        let label: Vec<u16> = name
            .replace('&', "&&")
            .encode_utf16()
            .chain(std::iter::once(0))
            .collect();
        let _ = AppendMenuW(
            theme_menu,
            theme_flag(theme),
            ID_TRAY_THEME_CUSTOM_BASE as usize + index,
            PCWSTR(label.as_ptr()),
        );
        listed.push(theme);
    }
    if let Ok(mut items) = TRAY_CUSTOM_THEMES.lock() {
        *items = listed;
    }

    // Font Size submenu, largest first (`FONT_SIZE_CHOICES` 400..70 percent). Value clamped by
    // `sanitize_text_font_scale_percent` (`0` -> 125); a value not in the list matches no row,
    // so no radio mark is shown.
    let font_scale = sanitize_text_font_scale_percent(snap.text_font_scale_percent);
    let font_menu_guard = MenuGuard::new()?;
    let font_menu = font_menu_guard.handle();

    let font_flag = |percent: u32| {
        MF_STRING
            | if font_scale == percent {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            }
    };
    // Pre-encoded `font_labels` live until the loop ends: `AppendMenuW` keeps only the pointer.
    let font_labels: Vec<Vec<u16>> = FONT_SIZE_CHOICES
        .iter()
        .map(|(percent, _)| {
            crate::lang::trf!("tray.percent", value => percent.to_string())
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, (percent, id)) in FONT_SIZE_CHOICES.iter().enumerate() {
        let _ = AppendMenuW(
            font_menu,
            font_flag(*percent),
            *id as usize,
            PCWSTR(font_labels[index].as_ptr()),
        );
    }
    let _ = append_translated_submenu(
        text_menu,
        MF_STRING,
        font_menu_guard,
        &crate::lang::tr!("tray.font_size"),
    );

    let markdown_mode = snap.markdown_mode;
    let markdown_menu_guard = MenuGuard::new()?;
    let markdown_menu = markdown_menu_guard.handle();

    let markdown_flag = |candidate: MarkdownMode| {
        MF_STRING
            | if markdown_mode == candidate {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            }
    };
    append_labeled_item(
        markdown_menu,
        markdown_flag(MarkdownMode::Rendered),
        ID_TRAY_MARKDOWN_RENDERED,
        &crate::lang::tr!("tray.markdown_rendered"),
    );
    append_labeled_item(
        markdown_menu,
        markdown_flag(MarkdownMode::Source),
        ID_TRAY_MARKDOWN_SOURCE,
        &crate::lang::tr!("tray.markdown_source"),
    );
    let _ = append_translated_submenu(
        text_menu,
        MF_STRING,
        markdown_menu_guard,
        &crate::lang::tr!("tray.markdown"),
    );

    // Render HTML (`render_html`, default false): draw `.htm`/`.html` as WebView2 pages instead
    // of markup; other text names (`.xhtml` included) and machines without WebView2 stay on the
    // text preview (`src/formats/text_formats.rs::is_html_extension`).
    let render_html = snap.render_html;
    append_labeled_item(
        text_menu,
        MF_STRING
            | if render_html {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_RENDER_HTML,
        &crate::lang::tr!("tray.render_html"),
    );

    let text_show_extensionless = snap.text_show_extensionless;
    append_labeled_item(
        text_menu,
        MF_STRING
            | if text_show_extensionless {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_TEXT_SHOW_EXTENSIONLESS,
        &crate::lang::tr!("tray.text_show_extensionless"),
    );

    let text_dont_preview_secrets = snap.text_dont_preview_secrets;
    append_labeled_item(
        text_menu,
        MF_STRING
            | if text_dont_preview_secrets {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_TEXT_DONT_PREVIEW_SECRETS,
        &crate::lang::tr!("tray.text_dont_preview_secrets"),
    );

    let _ = append_translated_submenu(
        preview_settings,
        MF_STRING,
        text_menu_guard,
        &crate::lang::tr!("kind.text"),
    );

    // Document kind half: a `Pin Mode` submenu — `Full Mode` (`pdf_full_mode`, default true:
    // fresh document pin uses the WebView2 PDF viewer instead of the single hover page),
    // separator, `Get Focused` (`pdf_autofocus`, default true: viewer takes keyboard on
    // reveal/resume), `Full Mode in Solo Pin Mode` (`solo_pin_mode`, default false). Get Focused
    // and Solo Pin Mode grey out while Full Mode is off. `Full Mode` / Solo Pin Mode are read at
    // a fresh pin's start and at pin end, never live over a standing pin; Get Focused is read
    // live at each reveal/resume (`src/engines/pdf_viewer.rs::pdf_autofocus`). Attached under
    // Document, not PDF: LibreOffice/ONLYOFFICE/ArtCraft/Calibre convert many documents to cached
    // PDFs that open in the same viewer (`docs/tray.md`).
    let pdf_autofocus = snap.pdf_autofocus;
    let pdf_full_mode = snap.pdf_full_mode;
    let solo_pin_mode = snap.solo_pin_mode;
    let pdf_pin_mode_guard = MenuGuard::new()?;
    let pdf_pin_mode = pdf_pin_mode_guard.handle();
    append_labeled_item(
        pdf_pin_mode,
        MF_STRING
            | if pdf_full_mode {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_PDF_FULL_MODE,
        &default_label(
            &crate::lang::tr!("tray.pdf_full_mode"),
            DEFAULT_PDF_FULL_MODE,
        ),
    );
    let _ = AppendMenuW(pdf_pin_mode, MF_SEPARATOR, 0, PCWSTR::null());
    append_labeled_item(
        pdf_pin_mode,
        MF_STRING
            // Get Focused is about the viewer's keyboard: grey it while Full Mode is off.
            | if pdf_full_mode {
                MF_ENABLED
            } else {
                MF_GRAYED
            }
            | if pdf_autofocus {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_PDF_AUTOFOCUS,
        &default_label(
            &crate::lang::tr!("tray.pdf_autofocus"),
            DEFAULT_PDF_AUTOFOCUS,
        ),
    );
    append_labeled_item(
        pdf_pin_mode,
        MF_STRING
            // Solo Pin Mode only decides whether a fresh pin starts whole; greyed while Full Mode is off.
            | if pdf_full_mode {
                MF_ENABLED
            } else {
                MF_GRAYED
            }
            | if solo_pin_mode {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_SOLO_PIN_MODE,
        &crate::lang::tr!("tray.solo_pin_mode"),
    );
    let pdf_menu_guard = MenuGuard::new()?;
    let pdf_menu = pdf_menu_guard.handle();
    let _ = append_translated_submenu(
        pdf_menu,
        MF_STRING,
        pdf_pin_mode_guard,
        &crate::lang::tr!("tray.pin_mode"),
    );
    let _ = append_translated_submenu(
        preview_settings,
        MF_STRING,
        pdf_menu_guard,
        &crate::lang::tr!("kind.document"),
    );

    // Theme menu (built above from `snap.theme` and custom `.tmTheme` names) is attached under
    // `System` below, between Language and the separator before `Edit Config.ini`/reset rows,
    // not on root beside Text.

    // Attach Preview Settings to root right after Preview Types (one row; children: General,
    // Image, Video, Audio, Text, Document — kinds without their own settings only have the
    // Preview Types gate).
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        preview_settings_guard,
        &crate::lang::tr!("tray.preview_settings"),
    );

    let _ = AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Timing submenu: Prioritize Keyboard (`prioritize_keyboard`, default true), Hover Delay
    // (`hover_delay_ms`, default 0 ms), Rehover Delay (`same_file_rehover_delay_ms`, default
    // 200 ms), Settling Delay (`settling_delay_ms`, default 0 ms); each delay lists
    // `TIMING_DELAY_CHOICES_MS` (0..=1000 ms) via `timing_delay_menu`.
    let timing_menu_guard = MenuGuard::new()?;
    let timing_menu = timing_menu_guard.handle();

    // First row: Prioritize Keyboard (default true) — Explorer keyboard input holds a parked
    // pointer back until the pointer moves, wheels, or a folder change hands control over
    // (`src/shell/explorer_hook/main_loop.rs`).
    let prioritize_keyboard = snap.prioritize_keyboard;

    append_labeled_item(
        timing_menu,
        MF_STRING
            | if prioritize_keyboard {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_PRIORITIZE_KEYBOARD,
        &crate::lang::tr!("tray.prioritize_keyboard"),
    );

    // Hover Delay: pointer dwell before a preview opens; UNIT: ms, default 0 (immediate).
    let hover_delay_ms = snap.hover_delay_ms;
    let delay_menu = timing_delay_menu(ID_TRAY_DELAY_BASE, hover_delay_ms, DEFAULT_HOVER_DELAY_MS)?;
    let _ = append_translated_submenu(
        timing_menu,
        MF_STRING,
        delay_menu,
        &crate::lang::tr!("tray.hover_delay"),
    );

    // Rehover Delay: suppression wait for the same file after its preview was dismissed; UNIT:
    // ms, default 200; effective wait is `max(hover_delay_ms, this)` (`main_loop.rs`).
    let same_file_rehover_delay_ms = snap.same_file_rehover_delay_ms;
    let rehover_delay_menu = timing_delay_menu(
        ID_TRAY_REHOVER_DELAY_BASE,
        same_file_rehover_delay_ms,
        DEFAULT_SAME_FILE_REHOVER_DELAY_MS,
    )?;
    let _ = append_translated_submenu(
        timing_menu,
        MF_STRING,
        rehover_delay_menu,
        &crate::lang::tr!("tray.rehover_delay"),
    );

    // Settling Delay: pointer rest time required before a pointer hover opens; UNIT: ms, default
    // 0 (no wait); keyboard previews are not gated (`main_loop.rs`).
    let settling_delay_ms = snap.settling_delay_ms;
    let settling_delay_menu = timing_delay_menu(
        ID_TRAY_SETTLING_DELAY_BASE,
        settling_delay_ms,
        DEFAULT_SETTLING_DELAY_MS,
    )?;
    let _ = append_translated_submenu(
        timing_menu,
        MF_STRING,
        settling_delay_menu,
        &crate::lang::tr!("tray.settling_delay"),
    );

    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        timing_menu_guard,
        &crate::lang::tr!("tray.timing"),
    );

    // Placement submenu: Position (`follow_cursor`) and Avoid (`avoid_mode`).
    let placement_menu_guard = MenuGuard::new()?;
    let placement_menu = placement_menu_guard.handle();

    // Position submenu: `Follow Cursor` or `Best Position` radios; one setting shown two ways.
    let follow_cursor = snap.follow_cursor;
    let position_menu_guard = MenuGuard::new()?;
    let position_menu = position_menu_guard.handle();

    // Default mark from `DEFAULT_FOLLOW_CURSOR` (false, so `Best Position` gets it); radio mark
    // shows the current `follow_cursor`.
    let position_item = |id: u16, label: &str, follows_cursor: bool| {
        append_labeled_item(
            position_menu,
            MF_STRING,
            id,
            &default_label(label, follows_cursor == DEFAULT_FOLLOW_CURSOR),
        );
    };
    position_item(
        ID_TRAY_POSITION_FOLLOW,
        &crate::lang::tr!("tray.position.follow_cursor"),
        true,
    );
    position_item(
        ID_TRAY_POSITION_BEST,
        &crate::lang::tr!("tray.position.best"),
        false,
    );
    let _ = CheckMenuRadioItem(
        position_menu,
        ID_TRAY_POSITION_FOLLOW as u32,
        ID_TRAY_POSITION_BEST as u32,
        if follow_cursor {
            ID_TRAY_POSITION_FOLLOW as u32
        } else {
            ID_TRAY_POSITION_BEST as u32
        },
        MF_BYCOMMAND.0,
    );

    let _ = append_translated_submenu(
        placement_menu,
        MF_STRING,
        position_menu_guard,
        &crate::lang::tr!("tray.position"),
    );

    // Avoid submenu (`append_avoid_menu`): `Nothing`, `Filename` (default), `Filename Column`,
    // `Details` (`AvoidMode`) — how far a preview stays clear of the item; radio mark on current.
    let avoid_mode = snap.avoid_mode;

    append_avoid_menu(
        placement_menu,
        &crate::lang::tr!("tray.avoid"),
        ID_TRAY_AVOID_BASE,
        avoid_mode,
    );

    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        placement_menu_guard,
        &crate::lang::tr!("tray.placement"),
    );

    // Scaling submenu: Bypass Placement (`bypass_placement`, default false), separator, then
    // per-kind scale submenus.
    let scaling_menu_guard = MenuGuard::new()?;
    let scaling_menu = scaling_menu_guard.handle();

    let bypass_placement = snap.bypass_placement;
    append_labeled_item(
        scaling_menu,
        MF_STRING
            | if bypass_placement {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_BYPASS_PLACEMENT,
        &crate::lang::tr!("tray.bypass_placement"),
    );
    let _ = AppendMenuW(scaling_menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Image, Video, Animated and Audio scale submenus. Image/Video/Animated use
    // `append_bitmap_scale_menu` (By Screen shares `FitToScreen` + reduced 75/50/25/10%, then By
    // Own Size shares 400..25%; default `Percent(100)` for all three). Audio uses
    // `append_audio_scale_menu` (display shares 25/20/15/10/7/5%, default 10%) because a sound
    // card has no file bitmap.
    let preview_scale = snap.preview_scale;
    let video_scale = snap.video_scale;
    let audio_scale = snap.audio_scale;
    let animated_scale = snap.animated_scale;

    append_bitmap_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.image"),
        ID_TRAY_SCALE_BASE,
        preview_scale,
        DEFAULT_PREVIEW_SCALE,
    );
    append_bitmap_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.video"),
        ID_TRAY_VIDEO_SCALE_BASE,
        video_scale,
        DEFAULT_VIDEO_SCALE,
    );
    append_bitmap_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.animated"),
        ID_TRAY_ANIMATED_SCALE_BASE,
        animated_scale,
        DEFAULT_ANIMATED_SCALE,
    );
    append_audio_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.audio"),
        ID_TRAY_AUDIO_SCALE_BASE,
        audio_scale,
        DEFAULT_AUDIO_SCALE,
    );

    // Vector, Text, Ebook, Document, Font, Design and 3D scale submenus, all through
    // `append_document_scale_menu` (display shares: FitToScreen + 75/50/25/10%; defaults
    // FitToScreen except Font 50%). 3D is last: a model scene has no own size and scales the
    // nominal 1280x800 box (`src/formats/f3d_render.rs::model_box`). `document_scale` covers both
    // Document halves (app-drawn and render-engine pages).
    let ebook_scale = snap.ebook_scale;
    let document_scale = snap.document_scale;
    let font_scale = snap.font_scale;
    let design_scale = snap.design_scale;
    let vector_scale = snap.vector_scale;
    let text_scale = snap.text_scale;
    let model_scale = snap.model_scale;

    append_document_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.vector"),
        ID_TRAY_VECTOR_SCALE_BASE,
        vector_scale,
        DEFAULT_VECTOR_SCALE,
    );
    append_document_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.text"),
        ID_TRAY_TEXT_SCALE_BASE,
        text_scale,
        DEFAULT_TEXT_SCALE,
    );
    append_document_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.ebook"),
        ID_TRAY_EBOOK_SCALE_BASE,
        ebook_scale,
        DEFAULT_EBOOK_SCALE,
    );
    append_document_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.document"),
        ID_TRAY_DOCUMENT_SCALE_BASE,
        document_scale,
        DEFAULT_DOCUMENT_SCALE,
    );
    append_document_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.font"),
        ID_TRAY_FONT_SCALE_BASE,
        font_scale,
        DEFAULT_FONT_SCALE,
    );
    append_document_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.design"),
        ID_TRAY_DESIGN_SCALE_BASE,
        design_scale,
        DEFAULT_DESIGN_SCALE,
    );
    // 3D model scale uses the document builder: the scene scales a nominal box, not a file size.
    append_document_scale_menu(
        scaling_menu,
        &crate::lang::tr!("kind.3d"),
        ID_TRAY_MODEL_SCALE_BASE,
        model_scale,
        DEFAULT_MODEL_SCALE,
    );

    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        scaling_menu_guard,
        &crate::lang::tr!("tray.scaling"),
    );

    // Information submenu between Scaling and Background: `Verbosity` (`Hover Preview` and
    // `Pin Mode` halves), separator, hover chrome style (`Chrome Bar`, `Chrome Bar (Transparent)`,
    // `Info Panel` submenu with Persist in Pin Mode/Position/Columns, `None` default); see
    // `src/shell/tray/submenus.rs::append_information_menu`, `HoverChromeBar`.
    append_information_menu(
        menu,
        snap.pin_info_mode,
        snap.hover_info_mode,
        snap.hover_chrome_bar,
        InfoPanelStyle {
            position: snap.hover_info_panel_position,
            horizontal: snap.hover_info_panel_horizontal,
            vertical: snap.hover_info_panel_vertical,
        },
        snap.hover_info_panel_persist_in_pin_mode,
    );

    // Background submenu: six kind halves in order — Image, Vector, HTML, Font, DDS, Design —
    // each listing its own backdrop choices and default via `append_background_menu`.
    let image_background = snap.image_background;
    let vector_background = snap.vector_background;
    let html_background = snap.html_background;
    let font_background = snap.font_background;
    let dds_background = snap.dds_background;
    let design_background = snap.design_background;
    let background_menu_guard = MenuGuard::new()?;
    let background_menu = background_menu_guard.handle();

    // Choices differ by half: Image/Vector/Font/Design use `BACKGROUND_CHOICES` (Transparent,
    // Black, White, Checkerboard), HTML uses `HTML_BACKGROUND_CHOICES` (White, Black,
    // Checkerboard — no Transparent), DDS uses `DDS_BACKGROUND_CHOICES` (Black, White). Defaults:
    // Image/Vector/Design Checkerboard; HTML/Font/DDS White.
    append_background_menu(
        background_menu,
        &crate::lang::tr!("kind.image"),
        ID_TRAY_IMAGE_BACKGROUND_BASE,
        &BACKGROUND_CHOICES,
        image_background,
        DEFAULT_IMAGE_BACKGROUND,
    );
    append_background_menu(
        background_menu,
        &crate::lang::tr!("kind.vector"),
        ID_TRAY_VECTOR_BACKGROUND_BASE,
        &BACKGROUND_CHOICES,
        vector_background,
        DEFAULT_VECTOR_BACKGROUND,
    );
    append_background_menu(
        background_menu,
        &crate::lang::tr!("kind.html"),
        ID_TRAY_HTML_BACKGROUND_BASE,
        &HTML_BACKGROUND_CHOICES,
        html_background,
        DEFAULT_HTML_BACKGROUND,
    );
    append_background_menu(
        background_menu,
        &crate::lang::tr!("kind.font"),
        ID_TRAY_FONT_BACKGROUND_BASE,
        &BACKGROUND_CHOICES,
        font_background,
        DEFAULT_FONT_BACKGROUND,
    );
    append_background_menu(
        background_menu,
        &crate::lang::tr!("kind.dds"),
        ID_TRAY_DDS_BACKGROUND_BASE,
        &DDS_BACKGROUND_CHOICES,
        dds_background,
        DEFAULT_DDS_BACKGROUND,
    );
    append_background_menu(
        background_menu,
        &crate::lang::tr!("kind.design"),
        ID_TRAY_DESIGN_BACKGROUND_BASE,
        &BACKGROUND_CHOICES,
        design_background,
        DEFAULT_DESIGN_BACKGROUND,
    );

    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        background_menu_guard,
        &crate::lang::tr!("tray.background"),
    );

    // Attach Volume to root below Background, above Performance: Video and Audio halves, each
    // with its two switches (`Normalize (Expensive)`, `Remember Level`) above its levels.
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        volume_menu_guard,
        &crate::lang::tr!("tray.volume"),
    );

    // Performance submenu: children in order — Disk Cache, Memory, Explorer Poll (`tick_ms`,
    // default 15 ms), Hardware Acceleration row (`video_hw_accel && mpv_installed`; greyed and
    // read off without mpv). Above Engine: what is spent while engines work.
    let performance_menu_guard = MenuGuard::new()?;
    let performance_menu = performance_menu_guard.handle();

    // Disk Cache submenu: temporary-file budgets, sizes largest first (0..128 GB), default marked
    // per cache (`cache_size_label`) — Document (rendered pages, default 256 MB), Image
    // (ImageMagick-developed PNGs, default 512 MB), General (extracted subtitles incl. attached
    // fonts + audio-track probe memo, default 128 MB; `0` disables subtitle extraction). RAM
    // caches are under `Memory`.
    let image_cache_mb = snap.image_cache_mb;
    let document_cache_mb = snap.document_cache_mb;
    let image_disk_cache_mb = snap.image_disk_cache_mb;
    let general_disk_cache_mb = snap.general_disk_cache_mb;

    let disk_cache_menu_guard = MenuGuard::new()?;
    let disk_cache_menu = disk_cache_menu_guard.handle();

    // One builder for every cache-size submenu: labels outlive `AppendMenuW` (pointer payload),
    // and each cache passes its own default size for the label's default mark.
    let sizes_menu =
        |base: u16, held: u32, default_mb: u32, choices: &[u32]| -> Option<MenuGuard> {
            let menu_guard = MenuGuard::new()?;
            let menu = menu_guard.handle();
            let labels: Vec<Vec<u16>> = choices
                .iter()
                .map(|megabytes| {
                    cache_size_label(*megabytes, default_mb)
                        .encode_utf16()
                        .chain(std::iter::once(0))
                        .collect()
                })
                .collect();

            for (index, _) in choices.iter().enumerate() {
                let _ = unsafe {
                    AppendMenuW(
                        menu,
                        MF_STRING,
                        (base + index as u16) as usize,
                        PCWSTR(labels[index].as_ptr()),
                    )
                };
            }

            // Unlisted (hand-edited) size: leave every item unmarked rather than mark the nearest.
            if let Some(index) = choices.iter().position(|megabytes| *megabytes == held) {
                let _ = unsafe {
                    CheckMenuRadioItem(
                        menu,
                        base as u32,
                        (base + choices.len() as u16 - 1) as u32,
                        (base + index as u16) as u32,
                        MF_BYCOMMAND.0,
                    )
                };
            }

            Some(menu_guard)
        };

    // Image memory cache (`image_cache_mb`, default 128 MB, 0 disables): decoded frames held in
    // RAM between hovers; fourth cache with Disk Cache's three, and the only one not on disk,
    // hence under Memory, not Disk Cache.
    let image_menu = sizes_menu(
        ID_TRAY_IMAGE_CACHE_BASE,
        image_cache_mb,
        DEFAULT_IMAGE_CACHE_MB,
        &IMAGE_CACHE_SIZE_CHOICES_MB[..],
    )?;

    for (name, base, held, default_mb, choices) in [
        (
            crate::lang::tr!("kind.document"),
            ID_TRAY_DOCUMENT_CACHE_BASE,
            document_cache_mb,
            DEFAULT_DOCUMENT_CACHE_MB,
            &DISK_CACHE_SIZE_CHOICES_MB[..],
        ),
        (
            crate::lang::tr!("kind.image"),
            ID_TRAY_IMAGE_DISK_CACHE_BASE,
            image_disk_cache_mb,
            DEFAULT_IMAGE_DISK_CACHE_MB,
            &DISK_CACHE_SIZE_CHOICES_MB[..],
        ),
        (
            crate::lang::tr!("tray.general"),
            ID_TRAY_GENERAL_DISK_CACHE_BASE,
            general_disk_cache_mb,
            DEFAULT_GENERAL_DISK_CACHE_MB,
            &DISK_CACHE_SIZE_CHOICES_MB[..],
        ),
    ] {
        let sizes = sizes_menu(base, held, default_mb, choices)?;
        let _ = append_translated_submenu(disk_cache_menu, MF_STRING, sizes, &name);
    }

    let _ = append_translated_submenu(
        performance_menu,
        MF_STRING,
        disk_cache_menu_guard,
        &crate::lang::tr!("tray.disk_cache"),
    );

    // Memory submenu: RAM caches and ceilings — Respect Away Timer, separator, Decode Budget
    // (`decode_budget_gb`, default 1 GB: per-hover read/decode ceiling for one file; oversized
    // yields no preview), separator, Image (`image_cache_mb`, 128 MB), Animated Image
    // (`animated_webp_budget_mb`, 512 MB: pinned animation frame run, `src/ui/preview_window/pin_index.rs::index_room`),
    // Others (`others_cache_mb`, 128 MB: parsed pages, archive listings, developed PNG).
    let decode_budget_gb = sanitize_decode_budget_gb(snap.decode_budget_gb);
    let animated_webp_budget_mb = sanitize_animated_webp_budget_mb(snap.animated_webp_budget_mb);
    let others_cache_mb = sanitize_others_cache_mb(snap.others_cache_mb);

    let budget_menu_guard = MenuGuard::new()?;
    let budget_menu = budget_menu_guard.handle();

    let budget_labels: Vec<Vec<u16>> = DECODE_BUDGET_CHOICES_GB
        .iter()
        .map(|gigabytes| {
            decode_budget_label(*gigabytes)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, _) in DECODE_BUDGET_CHOICES_GB.iter().enumerate() {
        let _ = AppendMenuW(
            budget_menu,
            MF_STRING,
            (ID_TRAY_DECODE_BUDGET_BASE + index as u16) as usize,
            PCWSTR(budget_labels[index].as_ptr()),
        );
    }

    // Unlisted (hand-edited) ceiling: leave every item unmarked rather than mark the nearest.
    if let Some(index) = DECODE_BUDGET_CHOICES_GB
        .iter()
        .position(|gigabytes| *gigabytes == decode_budget_gb)
    {
        let _ = CheckMenuRadioItem(
            budget_menu,
            ID_TRAY_DECODE_BUDGET_BASE as u32,
            (ID_TRAY_DECODE_BUDGET_BASE + DECODE_BUDGET_CHOICES_GB.len() as u16 - 1) as u32,
            (ID_TRAY_DECODE_BUDGET_BASE + index as u16) as u32,
            MF_BYCOMMAND.0,
        );
    }

    // Animated Image budget submenu: RAM held for a pinned animation's frame run (default 512 MB;
    // shared by the player run and background index,
    // `src/ui/preview_window/pin_index.rs::index_room`).
    let animated_webp_menu_guard = MenuGuard::new()?;
    let animated_webp_menu = animated_webp_menu_guard.handle();
    let animated_webp_labels: Vec<Vec<u16>> = ANIMATED_WEBP_BUDGET_CHOICES_MB
        .iter()
        .map(|megabytes| {
            animated_webp_budget_label(*megabytes)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, _) in ANIMATED_WEBP_BUDGET_CHOICES_MB.iter().enumerate() {
        let _ = AppendMenuW(
            animated_webp_menu,
            MF_STRING,
            (ID_TRAY_ANIMATED_WEBP_BUDGET_BASE + index as u16) as usize,
            PCWSTR(animated_webp_labels[index].as_ptr()),
        );
    }

    if let Some(index) = ANIMATED_WEBP_BUDGET_CHOICES_MB
        .iter()
        .position(|megabytes| *megabytes == animated_webp_budget_mb)
    {
        let _ = CheckMenuRadioItem(
            animated_webp_menu,
            ID_TRAY_ANIMATED_WEBP_BUDGET_BASE as u32,
            (ID_TRAY_ANIMATED_WEBP_BUDGET_BASE + ANIMATED_WEBP_BUDGET_CHOICES_MB.len() as u16 - 1)
                as u32,
            (ID_TRAY_ANIMATED_WEBP_BUDGET_BASE + index as u16) as u32,
            MF_BYCOMMAND.0,
        );
    }

    // Others cache (`others_cache_mb`, default 128 MB): one shared LRU byte budget for parsed text
    // documents, archive listings and the one developed PNG too large for the frame cache
    // (`src/others_cache.rs::trim`); `0` holds nothing between hovers.
    let others_menu_guard = MenuGuard::new()?;
    let others_menu = others_menu_guard.handle();
    let others_labels: Vec<Vec<u16>> = OTHERS_CACHE_SIZE_CHOICES_MB
        .iter()
        .map(|megabytes| {
            cache_size_label(*megabytes, DEFAULT_OTHERS_CACHE_MB)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, _) in OTHERS_CACHE_SIZE_CHOICES_MB.iter().enumerate() {
        let _ = AppendMenuW(
            others_menu,
            MF_STRING,
            (ID_TRAY_OTHERS_CACHE_BASE + index as u16) as usize,
            PCWSTR(others_labels[index].as_ptr()),
        );
    }

    if let Some(index) = OTHERS_CACHE_SIZE_CHOICES_MB
        .iter()
        .position(|megabytes| *megabytes == others_cache_mb)
    {
        let _ = CheckMenuRadioItem(
            others_menu,
            ID_TRAY_OTHERS_CACHE_BASE as u32,
            (ID_TRAY_OTHERS_CACHE_BASE + OTHERS_CACHE_SIZE_CHOICES_MB.len() as u16 - 1) as u32,
            (ID_TRAY_OTHERS_CACHE_BASE + index as u16) as u32,
            MF_BYCOMMAND.0,
        );
    }

    // Memory submenu children in order: Respect Away Timer, separator, Decode Budget, separator,
    // Image, Animated Image, Others. Decode Budget is the per-file read/decode ceiling (decides
    // whether a file is answered at all); the other three are caches kept between hovers.
    let memory_menu_guard = MenuGuard::new()?;
    let memory_menu = memory_menu_guard.handle();

    // Respect Away Timer (`respect_away_timer`, default true): first row — a rule for all memory
    // caches, not a size. When `Engine -> Away Timer` fires (run away = no hover/preview/pin
    // activity), RAM caches are flushed too: decoded frames, pinned-animation runs, metadata
    // memos, Others; only when nothing of ours is on screen, and once per away period
    // (`src/app/away_flush.rs`, `src/app/afk.rs`). Off: Away Timer bounds engines only.
    append_labeled_item(
        memory_menu,
        MF_STRING
            | if snap.respect_away_timer {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_RESPECT_AWAY_TIMER,
        &crate::lang::tr!("tray.respect_away_timer"),
    );
    let _ = AppendMenuW(memory_menu, MF_SEPARATOR, 0, PCWSTR::null());

    let _ = append_translated_submenu(
        memory_menu,
        MF_STRING,
        budget_menu_guard,
        &crate::lang::tr!("tray.decode_budget"),
    );
    let _ = AppendMenuW(memory_menu, MF_SEPARATOR, 0, PCWSTR::null());
    let _ = append_translated_submenu(
        memory_menu,
        MF_STRING,
        image_menu,
        &crate::lang::tr!("kind.image"),
    );
    let _ = append_translated_submenu(
        memory_menu,
        MF_STRING,
        animated_webp_menu_guard,
        &crate::lang::tr!("tray.animated_image_memory"),
    );
    let _ = append_translated_submenu(
        memory_menu,
        MF_STRING,
        others_menu_guard,
        &crate::lang::tr!("tray.others"),
    );

    let _ = append_translated_submenu(
        performance_menu,
        MF_STRING,
        memory_menu_guard,
        &crate::lang::tr!("tray.memory"),
    );

    // Explorer Poll submenu: hook loop tick rate while Explorer has focus (`tick_ms`, default
    // 15 ms, choices 15/31/47/63/78 ms — `TICK_CHOICES_MS`; clamped 8..=1000). App rate, not a
    // hover delay: trades move latency against CPU (`src/shell/explorer_hook/main_loop.rs`).
    let tick_ms = snap.tick_ms;

    append_tick_menu(
        performance_menu,
        &crate::lang::tr!("tray.explorer_poll"),
        ID_TRAY_TICK_BASE,
        tick_ms,
    );

    let mpv_installed = VideoEngine::Mpv.installed();
    let video_hw_accel = snap.video_hw_accel;

    append_labeled_item(
        performance_menu,
        MF_STRING
            | if video_hw_accel && mpv_installed {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            }
            | if mpv_installed { MF_ENABLED } else { MF_GRAYED },
        ID_TRAY_VIDEO_HW_ACCEL,
        &crate::lang::tr!("tray.video_hw_accel"),
    );

    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        performance_menu_guard,
        &crate::lang::tr!("tray.performance"),
    );

    // Engine submenu (root, below Performance): Away Timer, then engine choice submenus (Video
    // Engine, Office Engine), then TTL submenus — Office Engine TTL (MS Office + LibreOffice),
    // WebView2, WebView2 PDF, MPV, F3D. TTL menus grey out when the engine is absent
    // (`webview_preview::is_available`, `codecs::mpv_available`, `f3d_render::available`).
    let engine_menu_guard = MenuGuard::new()?;
    let engine_menu = engine_menu_guard.handle();

    // Away Timer (`afk_timer_seconds`, default 60 s; choices 15 s..1 h longest-first): first row
    // because every TTL submenu below offers `Until Away`, which means this timer. UNIT: seconds;
    // `Away` engines expire when the run has had no hover/preview/pin activity for this long OR
    // one engine's own idle reaches it; also caps `respect_away_timer` flushes (see
    // `src/app/afk.rs::engine_is_idle`, `src/app/away_flush.rs`).
    append_afk_timer_menu(engine_menu, snap);

    let _ = AppendMenuW(engine_menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Video Engine and Office Engine submenus: all engine choices. Video offers five rows (`Best`
    // default, `MPV` and `FFmpeg` path submenus, `Native`, `Native (FFmpeg above 3.2MP)`);
    // Office offers Microsoft Office, LibreOffice and ONLYOFFICE path submenus, ArtCraft submenu
    // (Enabled + member pickers), separator, `Fallback` submenu. Unavailable engines are greyed
    // row by row.
    append_video_engine_menu(engine_menu, snap);
    append_office_engine_menu(engine_menu, snap);

    // Separator: engine choices above; keeping-time TTLs below.
    let _ = AppendMenuW(engine_menu, MF_SEPARATOR, 0, PCWSTR::null());

    let office_idle = snap.office_engine_idle;

    // Office Engine TTL: one setting for both kept processes — Microsoft Office and LibreOffice
    // (`office_engine_idle`, default Away; `Seconds(0)` = fresh engine per document).
    append_engine_idle_menu(
        engine_menu,
        &crate::lang::tr!("tray.office_engine_idle"),
        ID_TRAY_ENGINE_IDLE_BASE,
        office_idle,
        true,
    );

    let webview_idle = snap.webview_idle;

    append_engine_idle_menu(
        engine_menu,
        &crate::lang::tr!("tray.webview_idle"),
        ID_TRAY_WEBVIEW_IDLE_BASE,
        webview_idle,
        webview_preview::is_available(),
    );

    let webview_pdf_idle = snap.webview_pdf_idle;

    append_engine_idle_menu(
        engine_menu,
        &crate::lang::tr!("tray.webview_pdf_idle"),
        ID_TRAY_WEBVIEW_PDF_IDLE_BASE,
        webview_pdf_idle,
        webview_preview::is_available(),
    );

    let mpv_idle = snap.video_engine_idle;

    append_engine_idle_menu(
        engine_menu,
        &crate::lang::tr!("tray.mpv_idle"),
        ID_TRAY_MPV_IDLE_BASE,
        mpv_idle,
        codecs::mpv_available(),
    );

    let f3d_idle = snap.f3d_idle;

    append_engine_idle_menu(
        engine_menu,
        &crate::lang::tr!("tray.f3d_idle"),
        ID_TRAY_F3D_IDLE_BASE,
        f3d_idle,
        crate::formats::f3d_render::available(),
    );

    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        engine_menu_guard,
        &crate::lang::tr!("tray.engine"),
    );

    refresh_codecs();
    append_codecs_menu(menu, snap);

    let custom_preview_menu_guard = MenuGuard::new()?;
    let custom_preview_menu = custom_preview_menu_guard.handle();
    append_labeled_item(
        custom_preview_menu,
        MF_STRING
            | if snap.custom_preview_enabled {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_CUSTOM_PREVIEW_ENABLE,
        &crate::lang::tr!("tray.custom_preview.enable"),
    );
    append_labeled_item(
        custom_preview_menu,
        MF_STRING,
        ID_TRAY_CUSTOM_PREVIEW_EDIT,
        &crate::lang::tr!("tray.custom_preview.edit"),
    );
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        custom_preview_menu_guard,
        &crate::lang::tr!("tray.custom_preview"),
    );

    let _ = AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null());

    let offered = snap.check_for_updates.then(updates::available).flatten();
    if let Some(version) = offered {
        append_labeled_item(
            menu,
            MF_STRING,
            ID_TRAY_UPDATE,
            &update_available_label(&version),
        );
    }

    let system_menu_guard = MenuGuard::new()?;
    let system_menu = system_menu_guard.handle();

    let check_for_updates = snap.check_for_updates;
    let silent_auto_update = snap.silent_auto_update;
    append_labeled_item(
        system_menu,
        MF_STRING
            | if check_for_updates {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_CHECK_UPDATES,
        &crate::lang::tr!("tray.check_for_updates"),
    );

    // Silent Auto-Update (`silent_auto_update`, default false): install found updates without
    // asking, only while `the_app_is_idle` holds (no pin or detached window, held preview, engine
    // page, dialog, tray/pin menu); otherwise the install stays owed (`AWAITING_INSTALL`) until
    // idle. Greyed while Check for Updates is off (`src/app/updates.rs`).
    let silent_flags = MF_STRING
        | if silent_auto_update {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        }
        | if check_for_updates {
            MF_ENABLED
        } else {
            MF_GRAYED
        };
    append_labeled_item(
        system_menu,
        silent_flags,
        ID_TRAY_SILENT_AUTO_UPDATE,
        &crate::lang::tr!("tray.silent_auto_update"),
    );

    // Separator: update rows above; startup/elevation rows below.
    let _ = AppendMenuW(system_menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Run at Startup: checkmark and label from `startup::machine()` (machine is truth, not
    // config). `started()` requires the `Run` value present, enabled and naming this copy, or a
    // scheduled task present, enabled, at highest run level and naming this copy; a value
    // disabled in Task Manager/Settings starts nothing. `via_task = elevated_start ||
    // (!entry_present && task_present)`.
    let machine = startup::machine();
    let started = machine.started();
    let entry_present = machine.entry_present;
    let startup_enabled = started.runs();
    let elevated_start = started == startup::Started::Task;
    let via_task = elevated_start || (!machine.entry_present && machine.task_present);
    // `Machine::compat_elevation()`: the exe carries the `RUNASADMIN` compatibility mark (may be
    // set by hand). A `Run` value under it starts nothing, and `Run as Administrator` reads it as
    // on.
    let startup_elevated = machine.compat_elevation();
    let flags = MF_STRING
        | if startup_enabled {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };

    // Label precedence: mark set + entry present + not via task -> `elevated_task`; via task and
    // not running -> `task_off`; via task -> `via_task`; entry present but not running ->
    // `turned_off`; else plain `Run at Startup`.
    let label = if startup_elevated && !via_task && entry_present {
        crate::lang::tr!("tray.run_at_startup.elevated_task")
    } else if via_task && !startup_enabled {
        crate::lang::tr!("tray.run_at_startup.task_off")
    } else if via_task {
        crate::lang::tr!("tray.run_at_startup.via_task")
    } else if entry_present && !startup_enabled {
        crate::lang::tr!("tray.run_at_startup.turned_off")
    } else {
        crate::lang::tr!("tray.run_at_startup")
    };
    append_labeled_item(system_menu, flags, ID_TRAY_STARTUP, &label);

    // Run as Administrator: checkmark is machine state — `elevated_start || startup_elevated`,
    // i.e. `started() == Started::Task` OR the exe's `RUNASADMIN` mark (`Machine::compat_elevation`).
    // Disabled or other-copy tasks do not count; `elevated_start_wanted` ORs in the mark when
    // choosing the startup mechanism. Not greyed while Run at Startup is off: with
    // `run_at_startup` off, turning it on writes only the mark (no task/prompt/restart); turning
    // Run at Startup on later is when the elevated task write runs; turning it off clears the mark
    // (and task when Run at Startup is on) and hands over to the unelevated copy
    // (`src/shell/tray/commands/toggles.rs::toggle_run_as_administrator`).
    let administrator_files = MF_STRING
        | if elevated_start || startup_elevated {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };
    append_labeled_item(
        system_menu,
        administrator_files,
        ID_TRAY_RUN_AS_ADMINISTRATOR,
        &crate::lang::tr!("tray.run_as_administrator"),
    );

    // Elevate Hand-Offs (`elevate_hand_offs`, default false — safe side): off starts every
    // hand-off (default app, Open With, config, links, winget, installers) through the Shell's
    // unelevated token; on lets children inherit this process's elevated token (browser/player
    // would run as administrator). Enabled only while `elevation::is_elevated()` or Run as
    // Administrator is on (task or mark); turning it on confirms once, off does not; nothing is
    // restarted (`src/app/hand_off.rs::through_the_shell`, `toggle_elevate_hand_offs`).
    let app_is_elevated = crate::app::elevation::is_elevated();
    let hand_offs = MF_STRING
        | if snap.elevate_hand_offs {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        }
        | if app_is_elevated || elevated_start || startup_elevated {
            MF_ENABLED
        } else {
            MF_GRAYED
        };
    append_labeled_item(
        system_menu,
        hand_offs,
        ID_TRAY_ELEVATE_HAND_OFFS,
        &crate::lang::tr!("tray.elevate_hand_offs"),
    );

    let _ = AppendMenuW(system_menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Language then Theme, between separators: startup/elevation rows above; Edit Config.ini and
    // reset rows below. Language first (a user who cannot read the menu looks for it);
    // `populate_language_menu` fills the submenu and `MenuGuard::append_to` attaches it with a
    // pre-encoded label, then Theme (`theme_menu_guard`, built earlier) is attached.
    let language_menu_guard = MenuGuard::new()?;
    let language_menu = language_menu_guard.handle();
    populate_language_menu(language_menu);
    let language_label: Vec<u16> = crate::lang::tr!("tray.language")
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();
    let _ = language_menu_guard.append_to(system_menu, MF_STRING, PCWSTR(language_label.as_ptr()));

    let _ = append_translated_submenu(
        system_menu,
        MF_STRING,
        theme_menu_guard,
        &crate::lang::tr!("tray.theme"),
    );

    let _ = AppendMenuW(system_menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Edit Config.ini: opens the config file in its default app without confirming
    // (`src/shell/tray/commands/setters.rs::open_config_file`).
    append_labeled_item(
        system_menu,
        MF_STRING,
        ID_TRAY_OPEN_CONFIG,
        &crate::lang::tr!("tray.open_config"),
    );

    // Reset rows greyed when nothing would change: `settings_apart_from_recommended()` /
    // `lists_apart_from_built_in()` decide whether the row is offered and its greyed state
    // (`src/config/config/settings_io.rs`).
    let settings_apart = snap.settings_apart_from_recommended();
    let lists_apart = snap.lists_apart_from_built_in();

    let settings_flags = if settings_apart.is_empty() {
        MF_STRING | MF_GRAYED
    } else {
        MF_STRING
    };
    append_labeled_item(
        system_menu,
        settings_flags,
        ID_TRAY_RESET_SETTINGS,
        &crate::lang::tr!("tray.reset_settings"),
    );

    let lists_flags = if lists_apart.is_empty() {
        MF_STRING | MF_GRAYED
    } else {
        MF_STRING
    };
    append_labeled_item(
        system_menu,
        lists_flags,
        ID_TRAY_RESET_LISTS,
        &crate::lang::tr!("tray.reset_lists"),
    );

    // `Restore Pin Mode Window` (appended on root just before `System`, only while
    // `seam::the_pin_is_up()` is true; absent with no pin up): sends `PreviewMessage::PinRestore`
    // via `commands/restore.rs::restore_pin_mode` (calls `AllowSetForegroundWindow(ASFW_ANY)`
    // first); brings back a bubble/taskbar-collapsed pin or raises a hidden/behind pin and takes
    // the keyboard, writing no setting. `the_pin_is_up()` = any live block with `PIN_UP` set; a
    // detached window clears `PIN_UP` and does not count (`pin_detach.rs`).
    if crate::app::seam::the_pin_is_up() {
        append_labeled_item(
            menu,
            MF_STRING,
            ID_TRAY_PIN_RESTORE,
            &crate::lang::tr!("tray.pin_restore"),
        );
    }

    let system_label = system_menu_label(env!("CARGO_PKG_VERSION"));
    let _ = append_translated_submenu(menu, MF_STRING, system_menu_guard, &system_label);

    append_labeled_item(
        menu,
        MF_STRING,
        ID_TRAY_EXIT,
        &crate::lang::tr!("tray.exit"),
    );

    Some(())
}

/// `Language` submenu under `System`: radio group — `System Default ({language})` row
/// (`lang::system_default_name`) followed by one row per `lang::locales()` entry (English
/// first, then code; folder files added while running appear only after the next `boot`) — then
/// separator, `Open Language Folder`, and folder-file rows for the resolved locale
/// (`Add Missing Keys to File ({count})` only when `has_user_file && !file_error && missing > 0`;
/// `Use Built-in Translation` when `has_user_file`).
///
/// Row name is the locale's own `_name` in its own script plus its code (`{name} ({code})`); an
/// unreadable file keeps its row with the `row_file_error` label while the baked fallback
/// answers. Radio mark comes from the locale in force (`lang::resolved`): `System Default` when
/// setting is empty/`system`, else the resolved locale's row (unknown code, or a locale past the
/// `MAX_TRAY_LANGUAGES` cap, falls back to index 0, English). Stores listed codes in
/// `TRAY_LANGUAGES` for click lookup (`set_language_from_menu`). The listed rows are truncated to
/// `MAX_TRAY_LANGUAGES` (`ids.rs`) so `ID_TRAY_LANGUAGE_BASE + index` never spills into
/// `ID_TRAY_LANGUAGE_OPEN_FOLDER`; the folder-file rows below still resolve against the full
/// `locales` list.
unsafe fn populate_language_menu(menu: HMENU) {
    let setting = crate::lang::setting();
    let resolved = crate::lang::resolved();
    let locales = crate::lang::locales();
    let listed_locales = listed_languages(&locales);

    let system_chosen =
        setting.trim().is_empty() || setting.eq_ignore_ascii_case(crate::lang::SYSTEM);
    let checked_id = if system_chosen {
        ID_TRAY_LANGUAGE_SYSTEM
    } else {
        let index = listed_locales
            .iter()
            .position(|locale| locale.code.eq_ignore_ascii_case(&resolved))
            .unwrap_or(0);
        ID_TRAY_LANGUAGE_BASE + index as u16
    };

    let system_label = crate::lang::trf!(
        "tray.language.system",
        language => crate::lang::system_default_name()
    );
    append_labeled_item(menu, MF_STRING, ID_TRAY_LANGUAGE_SYSTEM, &system_label);

    let _ = AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null());

    let mut listed = Vec::with_capacity(listed_locales.len());
    for (index, locale) in listed_locales.iter().enumerate() {
        let label = if locale.file_error {
            crate::lang::trf!(
                "tray.language.row_file_error",
                name => locale.name, code => locale.code
            )
        } else {
            crate::lang::trf!("tray.language.row", name => locale.name, code => locale.code)
        };
        append_labeled_item(
            menu,
            MF_STRING,
            ID_TRAY_LANGUAGE_BASE + index as u16,
            &label,
        );
        listed.push(locale.code.clone());
    }
    if let Ok(mut items) = TRAY_LANGUAGES.lock() {
        *items = listed;
    }

    let _ = CheckMenuRadioItem(
        menu,
        ID_TRAY_LANGUAGE_SYSTEM as u32,
        (ID_TRAY_LANGUAGE_BASE + listed_locales.len().saturating_sub(1) as u16) as u32,
        checked_id as u32,
        MF_BYCOMMAND.0,
    );

    let _ = AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null());

    append_labeled_item(
        menu,
        MF_STRING,
        ID_TRAY_LANGUAGE_OPEN_FOLDER,
        &crate::lang::tr!("tray.language.open_folder"),
    );

    // Folder-file rows for the resolved locale: merge only when the user file exists, has no
    // read error and `missing > 0` (label carries the count); use-builtin whenever
    // `has_user_file`.
    if let Some(current) = locales
        .iter()
        .find(|locale| locale.code.eq_ignore_ascii_case(&resolved))
    {
        if current.has_user_file && !current.file_error && current.missing > 0 {
            let label = crate::lang::trf!(
                "tray.language.merge",
                count => current.missing.to_string()
            );
            append_labeled_item(menu, MF_STRING, ID_TRAY_LANGUAGE_MERGE, &label);
        }
        if current.has_user_file {
            append_labeled_item(
                menu,
                MF_STRING,
                ID_TRAY_LANGUAGE_USE_BUILTIN,
                &crate::lang::tr!("tray.language.use_builtin"),
            );
        }
    }
}

/// The slice of `locales` the `Language` submenu lists as radio rows: at most
/// `MAX_TRAY_LANGUAGES` entries, so `ID_TRAY_LANGUAGE_BASE + index` stays inside the
/// `ID_TRAY_LANGUAGE_BASE..ID_TRAY_LANGUAGE_OPEN_FOLDER` id span (`ids.rs`).
fn listed_languages(locales: &[crate::lang::LocaleInfo]) -> &[crate::lang::LocaleInfo] {
    &locales[..locales.len().min(MAX_TRAY_LANGUAGES)]
}

/// Label for the `Subtitles` row: `Subtitles (MPV)` when mpv will play (`engine == Mpv`, or
/// `Best` with mpv installed) — mpv loads embedded tracks and nearby `.srt` itself, no
/// extraction; `Subtitles (Expensive)` otherwise (app probes the film and copies a track out
/// with FFmpeg).
///
/// GOTCHA: uses the configured `video_engine` (and handed-in `mpv_installed`), not the hovered
/// file; a per-file label would need per-file routing
/// (`src/ui/preview_window/video_hw.rs::resolve_video_engine`).
pub(super) fn subtitles_label(engine: VideoEngine, mpv_installed: bool) -> String {
    let mpv_plays = engine == VideoEngine::Mpv || (engine == VideoEngine::Best && mpv_installed);

    if mpv_plays {
        crate::lang::tr!("tray.subtitles_mpv")
    } else {
        crate::lang::tr!("tray.subtitles_expensive")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn locale(code: &str) -> crate::lang::LocaleInfo {
        crate::lang::LocaleInfo {
            code: code.to_string(),
            name: code.to_string(),
            has_user_file: false,
            file_error: false,
            missing: 0,
        }
    }

    /// `listed_languages` caps the `Language` submenu rows at `MAX_TRAY_LANGUAGES`, so
    /// `ID_TRAY_LANGUAGE_BASE + index` cannot spill into `ID_TRAY_LANGUAGE_OPEN_FOLDER`, and
    /// keeps the order `lang::locales()` gave; fewer locales pass through unchanged.
    #[test]
    fn the_language_menu_lists_no_more_than_the_id_span_allows() {
        let over: Vec<_> = (0..MAX_TRAY_LANGUAGES + 5)
            .map(|index| locale(&format!("l{index}")))
            .collect();
        let listed = listed_languages(&over);
        let last_code = format!("l{}", MAX_TRAY_LANGUAGES - 1);
        assert_eq!(listed.len(), MAX_TRAY_LANGUAGES);
        assert_eq!(listed.first().map(|entry| entry.code.as_str()), Some("l0"));
        assert_eq!(
            listed.last().map(|entry| entry.code.as_str()),
            Some(last_code.as_str())
        );

        let exact: Vec<_> = (0..MAX_TRAY_LANGUAGES)
            .map(|index| locale(&format!("l{index}")))
            .collect();
        assert_eq!(listed_languages(&exact).len(), MAX_TRAY_LANGUAGES);
        assert!(listed_languages(&[]).is_empty());
    }
}
