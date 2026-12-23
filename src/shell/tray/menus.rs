//! The menu itself: the popup that opens on a click, built in one pass.
//!
//! This is the whole of what a user sees when they right-click the tray icon, in the order
//! they see it: each row, each submenu hanging off one, and the checkmark or the radio mark
//! that says which of the choices the setting is on. Every value menu says two things about
//! itself - which item is current, and which one a setting nobody has changed would be - and
//! the second is read from the setting rather than written into the label, so a default that
//! moves takes the mark with it (see `submenus::default_label`).
//!
//! The builders this menu is assembled from are one per submenu and live in `submenus`; the
//! handlers a click reaches are in `commands`.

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
    MAX_TRAY_CUSTOM_THEMES, OTHERS_CACHE_SIZE_CHOICES_MB, TRAY_CUSTOM_THEMES, TRAY_LANGUAGES,
    ZOOM_BACKGROUND_CHOICES,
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
    // The row that asked for the update check is the one a silent install landing mid-click would
    // take away, so a menu is open from here to the moment `TrackPopupMenu` returns — before
    // `DestroyMenu`, since the install it holds back ends this app and a menu whose window is gone
    // is no menu at all (see `updates::note_a_menu_is_open`).
    updates::note_a_menu_is_open(true);
    let open_guard = MenuOpenGuard;

    // **And the startup entry is asked about at every opening of this menu, not only at a start.**
    // It is three registry reads in the ordinary case — the value, the flag Windows keeps beside it,
    // and the command line in it — and what it buys is that the row a user is about to read and the
    // entry a logon will run are the same fact: a `config.ini` hand-edited to `run_at_startup=true`
    // is written here, and an entry a cleaner removed, switched off in Windows, or left pointing at
    // another copy is put right before the checkmark is drawn from it (see
    // `startup::honour_the_configuration`). It is taken before the snapshot below so that the file's
    // own copy of the setting, which this can put right, is read after the correcting rather than
    // before it.
    crate::app::startup::honour_the_configuration();

    // Lock released before the publish: the message a publish sends locks `CONFIG` again on
    // the preview loop. A level this process wrote itself is not an edit, and is not reported
    // as one (see `reload_from_disk_keeping_our_own_levels`).
    let (changed, snap) = {
        let mut config = CONFIG.lock().unwrap_or_else(|e| e.into_inner());
        let changed = config.reload_from_disk_keeping_our_own_levels();
        (changed, config.clone())
    };

    // A level hand-edited into config.ini reaches a pin already playing, which holds a level of
    // its own; an unchanged half is left alone so opening the menu does not push the file's
    // level onto a knob dragged elsewhere (see `tray_volume_moved`).
    if changed.0 {
        send_preview(PreviewMessage::TrayVolume { audio: false });
    }
    if changed.1 {
        send_preview(PreviewMessage::TrayVolume { audio: true });
    }

    updates::request_check();

    populate_context_menu(menu, &snap)?;

    // Get cursor position and show menu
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

/// Build the entire tray popup menu from one consistent `AppConfig` snapshot (zero `CONFIG` locks).
pub(super) unsafe fn populate_context_menu(
    menu: HMENU,
    snap: &crate::config::config::AppConfig,
) -> Option<()> {
    // The `language` setting is read afresh with the rest of the file on every opening of this
    // menu, so a line hand-edited into `config.ini` reaches the words here — and a setting the
    // tray wrote already resolved at the click, which this answers at once for nothing having
    // moved.
    crate::lang::sync_to(&snap.language);

    // Add "Enable Preview" with checkmark, naming the key that throws the same switch from
    // Explorer so the shortcut is visible where the setting is.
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

    // The `Preview Mode` submenu, built here and hung from the root below `Pin Mode` (see
    // the pin's own submenu below): what this run shows at all — both hovers and pins,
    // hovers with pins taken up only by promoting a live hover, only hovers, or only pins — the
    // gate in front of the toggle key's two gates, and below a
    // separator the two keys that hold previews back and turn them on and off under it. The four
    // answers are one setting shown with a bullet: exactly one of them is in force.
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

    // Add the "Trigger Key (Alt)" submenu: whether the key is watched at all, the
    // key it watches, and what holding it does. Which of the two modes is active is
    // shown with radio marks, because only one of them can be.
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

    // The key itself first: with it off, nothing watches it, and the two items
    // below say what holding it would do.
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

    // The second switch: whether the key reaches a pin. Off, which is where it starts, a pinned
    // preview is not the key's to take down — the key is not read while one is up, collapsed into
    // its bubble or not — and the two rows below are about hovers alone.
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

    // The `Toggle Key (F7)` submenu: what one press of the key turns on and off under the mode —
    // both gates, the hover gate, or the pin gate — shown with a bullet, exactly one in force.
    // Greyed while any mode but `Both` stands: there is only the one gate under it to flip, so
    // the choice has nothing to choose between and the key turns that gate either way (see
    // `toggle_by_the_toggle_key`) — in `HoverPromotion` the hover gate, which leaves a pin
    // already standing where it is but makes a new promotion uninvokable anywhere until a
    // hover can be raised again.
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

    // And the "Pin Mode" submenu, hung from the root above `Preview Mode`, which is the pin's own
    // business: whether a pin that is up is shown another file while the user picks one, and where
    // a pin the minimize button puts away goes. Whether a pin may be taken up at all is the mode's
    // and the toggle key's gates (`Preview Mode` below it), so there is no Enable row of its own
    // here any more.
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
    // The `Always on Top` submenu: whether a pin stays over other windows, and the switch
    // under it that says whether that also reaches a detached window — a window of its own
    // keeps the answer it was detached with unless `Shared Across Windows` says otherwise
    // (see `pin_always_on_top_for`).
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

    // The `Shortcuts` submenu below `Always on Top`, above `Out of Focus`: the switches of the
    // pin mode shortcut's own reach and precedence — the three radio answers of its reach
    // (`Global Mode`, `Explorer Only` and `In-Focus Only`, the third the default) and whether
    // the mode in force reaches an always-on-top pin (`Affect Always On Top`, on), then a rule,
    // then whether it wins over a Space shortcut the file on screen has (`Prioritize Shortcuts`,
    // off). The submenu's name is plural because it holds them, and it names the pin key the way
    // `Pin Mode Only` does (see `append_pin_shortcuts_menu`).
    append_pin_shortcuts_menu(
        pin_menu,
        pin_shortcuts_mode,
        pin_shortcuts_global_mode_affect_always_on_top,
        pin_shortcuts_prioritize,
        &snap.pin_key,
    );

    // The `Out of Focus` submenu: what a pin that is up does when it loses the focus it held —
    // nothing, which leaves it standing as it always has, or closing it as soon as focus moves
    // elsewhere. The two are one of two rather than a switch, so they carry a bullet apiece and
    // the setting picks between them (see `PinOutOfFocus`), with nothing marked as the answer the
    // app starts at. A collapsed pin is not closed by it, and neither is a detached window.
    //
    // A rule separates the two answers from the `Affect Always On Top` row they share, whether
    // `Close` also closes a pin whose `Always on Top` row is on — greyed while `Close` is not
    // chosen, because it says nothing then.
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

    // The `Update Preview` submenu: whether a pin that is up is shown the file the user picks
    // next — the one the pointer clicks, or the one the keyboard selects — whether being told
    // brings it in front of what it was behind, and whether the pointer's own hover is one of the
    // ways it is told about one. A pin is a window to read or to watch, so all three are off the
    // pin's own row rather than part of it.
    //
    // The two rows below the first are greyed while it is off, because they say nothing then: a
    // pin that follows nothing has no update to come forward for, and one that follows nothing
    // does not follow a hover either. A row that could be ticked without effect would be a setting
    // a user cannot tell from one that does nothing.
    let update_menu_guard = MenuGuard::new()?;
    let update_menu = update_menu_guard.handle();
    append_labeled_item(
        update_menu,
        MF_STRING | if pin_update { MF_CHECKED } else { MF_UNCHECKED },
        ID_TRAY_PIN_UPDATE,
        &pin_update_label(),
    );
    // Then a separator, because the row above is the switch itself and the two below it are what
    // it does: whether an update comes to the front, and whether a hover is a second way the file
    // that update names is chosen. Both are greyed while it is off, as said above.
    let _ = AppendMenuW(update_menu, MF_SEPARATOR, 0, PCWSTR::null());
    // The raise sits first below the separator, because it and the follow are one row read in two
    // parts: the first says the pin is shown the file picked next, the second what it does about
    // standing behind the listing it was picked in — and the user who turns the second off is
    // asking about the very update the two of them describe.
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

    // The `Navigation` submenu: four anchors — Image, Video, Audio, Others, in menu
    // order — each with its own All/Same Category pair. The walk is anchored on the first
    // file pinned, so a video walks videos while a document walks end to end (see
    // `nav_mode_for`).
    append_pin_nav_menu(
        pin_menu,
        pin_nav_image,
        pin_nav_video,
        pin_nav_audio,
        pin_nav_others,
    );

    // The `Minimize` submenu: where a pin the minimize button puts away goes. The two
    // places are one of two rather than a switch — a
    // minimize leaves either the round bubble on the desktop or the app's own button in the
    // taskbar, never both — so they carry a mark apiece and the setting picks between them (see
    // `PinMinimizeTo`), and the bubble is the answer the app starts at.
    //
    // What such a pin holds while it is away is no longer asked here: the two `Pause
    // on Minimize` rows hang under the kind's own `Pin Mode` instead, because a film and a sound
    // are two different things to want quiet and each kind's submenu is the one that knows
    // which of the two is on screen (see `append_pause_minimized_item`).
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

    // The `QoL` submenu below `Minimize`: the one taste for now, whether the menu is
    // asked for with `Ctrl`+right-click and a plain right-click navigates instead (see
    // `append_pin_qol_menu`).
    append_pin_qol_menu(pin_menu, snap.pin_ctrl_right_click_menu);

    // The row names no key: the pin key is named on **Preview Mode → Pin Mode Only** instead
    // (see `pin_only_mode_label`).
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        pin_menu_guard,
        &crate::lang::tr!("tray.pin_mode"),
    );

    // `Preview Mode` below `Pin Mode`, above `Preview Types`: hung here, after the pin's own
    // submenu, so the root reads in that order.
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        preview_mode_menu_guard,
        &crate::lang::tr!("tray.preview_mode"),
    );

    // Add the "Preview Types" submenu: one gate per kind of preview, on by
    // default, in three groups — what is looked at and heard, what is
    // read, and what is drawn — with a separator between each. A gate
    // is only whether previews of that kind may be shown at all — the
    // lists and settings that decide which files of that kind preview
    // are left alone, so switching one off and back on restores what
    // was configured.
    //
    // One gate covers each pair of a kind this app reads and the kind an engine draws for
    // it: an ImageMagick picture is a picture, a document LibreOffice drew is a document,
    // an archive PeaZip listed is an archive, and a book Calibre converted is a book, so
    // none of the four has a row here.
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
        // The three groups — media, things read, and graphics — are
        // separated because a preview is one of those three things,
        // and which of them a kind is, is the first thing the submenu
        // answers about it.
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

    // The `Preview Settings` submenu, below `Preview Types`: one half per kind that has
    // settings of its own beyond whether it previews at all — what its previews are like, the
    // level it is heard at, whether a hovered one goes round, what a *pinned* one does, and
    // where in a file a sound starts — so a film's settings and a sound's are two menus rather
    // than one (see `append_loop_item` and `append_pin_mode_menu`).
    //
    // `Preview Settings` holds what a preview *is* rather than what it is heard at: the film's own
    // subtitle tracks, whether a hovered one goes round, and what a *pinned* one does — the
    // levels of both kinds are one menu of their own (see `volume_menu`).
    //
    // The film's and the sound's halves used to carry the `Volume` halves the old `Volume` menu
    // held, with the sound's `Audio Seek` renamed `Seek` and its `Pin Mode Audio Seek` renamed
    // `Seek` too, inside `Pin Mode` beside the rest of a pinned sound's own rows.
    //
    // The film's and the sound's `Pause on Minimize` rows are read here, beside the shuffle and
    // the end of file they hang above: all three are what a *pinned* preview of that kind does,
    // and the two switches moved out of `Pin Mode → Minimize` for the same reason the submenus
    // are split in two — a film and a sound are two different things to want quiet.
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
        // Largest first, which is the order a level is looked for in: a pointer crossing a folder
        // of sounds is most often turning one down, and the whole of the scale standing at the top
        // is what the rest of the list is read against. The id a level is listed at stays the
        // table's own position — only the order the items are appended in is turned round — so a
        // click still names its level by the position it holds in `VOLUME_CHOICES` (see
        // `set_audio_volume`).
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

    // Each half carries one row the levels do not answer, and it sits above them: the loudness a file's
    // playing is measured to. A level is asked of the hover and this is asked of the file, and the
    // two are scaled into one another — what the file's own measured loudness is brought to is one
    // level, and the level under it is how much of that is heard (see `Normalize`). Both halves are
    // offered it because both can be heard; they start where they start, the way their levels do.
    let normalize_audio = snap.normalize_volume;
    let normalize_video = snap.normalize_video_volume;
    let remember_audio = snap.remember_audio_volume;
    let remember_video = snap.remember_video_volume;
    let video_subtitles = snap.video_subtitles;
    let video_engine = snap.video_engine;
    // Asked again here for the reason the `Components` rows are asked again: a machine that has just
    // been given FFmpeg is answered from the machine rather than from the hover that cached it
    // (see `codecs::refresh`).
    refresh_codecs();
    let normalize_available = codecs::normalize_available();

    // The two rows the levels do not answer, above them: the loudness a file's playing is measured to,
    // and whether a level turned on a pin is kept. The second is never greyed — it asks about this
    // app's own knob rather than about FFmpeg, so it acts on a machine that has no FFmpeg at all.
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
                        // A machine without FFmpeg has nothing that measures a loudness or applies
                        // one: the
                        // row is shown as what it is there — a switch that cannot act — rather than as a
                        // click that would do nothing (see `codecs::normalize_available`).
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

    // The `Volume` submenu's own two halves, hung from the tray rather than from either
    // kind: what a film and a sound are heard at is one question asked of both, so it is one
    // menu with a half apiece rather than a row of the film's and the sound's halves of
    // `Preview Settings` (see `append_switches` and `append_levels`).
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

    // The picture kind's own half, above the film's: the two questions a picture answers that
    // no other kind's rows answer for it — whether a *pinned* one takes the next file of the
    // folder at random, and what fills the band beside one the wheel has taken past its window.
    // A picture has no level to be heard at, nothing to go round at the end of, and nowhere in
    // it to start, so those two are the whole of it: a hover has no next file, and a step back
    // is the file before it either way (see `append_shuffle_item`).
    //
    // The zoom's backdrop hangs inside `Pin Mode` because a zoom is a pinned picture's — the
    // wheel reaches a hover nowhere — and it is one submenu rather than a `Zoom` holding a
    // `Background`, since a zoom has nothing else to list. It is a question of the window's
    // rather than the file's: what stands behind a picture nobody has touched is the
    // `Background → Image` setting above, while this band is what the zoom opened — so it
    // offers the three backdrops that fill a band rather than the four a preview can be drawn
    // over, and the paint reads it only for a picture with no transparency in it (see
    // `pinned_band_backdrop`).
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
    // Which metadata families are read, listed and applied. The card and the picture are
    // the two readers of it, so the submenu belongs to the picture kind's half rather than
    // to `General` (see `formats::metadata`).
    let metadata_settings = crate::formats::metadata::Settings {
        exif: snap.metadata_exif,
        iptc: snap.metadata_iptc,
        xmp: snap.metadata_xmp,
        c2pa: snap.metadata_c2pa,
        icc: snap.metadata_icc,
        maker_notes: snap.metadata_maker_notes,
    };
    append_metadata_menu(image_menu, metadata_settings);

    // The `General` half, above the kinds and before the picture's own: whether a preview is made
    // where a **browse dialog** is showing. It is not a question about a kind of file — the same
    // file is previewed or not depending only on which listing it is seen in — so it hangs above
    // the kinds rather than inside one of them, and it is a submenu of its own for the layout's own
    // reason: a `General` heading is where a row about *where* previews happen sits, and the kinds
    // below it each answer what a preview of their kind is like.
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
    // The same question asked of another kind of listing: Everything's results, where the files its
    // rows name are spread over every folder the search was pointed at. It is a row about *where* a
    // preview happens, which is why it sits here rather than with the kinds below.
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
    // And of the fourth kind: a Q-Dir frame's four panes, each showing one folder of its own.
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
    // The two GPU-drawn file managers that are supported by name: rustyfiles and Arke, both on where
    // the app starts. They sit in the same `General` submenu for the same reason the three above do —
    // a row about *where* a preview happens — and above a separator that sets the generic GPUI switch
    // apart from them, because that one is the catch-all rather than a named program.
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

    // The film kind's own rows: whether a hovered film goes round at the end of
    // it, and what a *pinned* one does — whether its forward steps shuffle, and what its end
    // does, which is stop there, go round, or step on to the next file that the `Shuffle` row
    // decides between the file beside it and a random one (see `append_loop_item` and
    // `append_pin_mode_menu`).
    let video_preview_guard = MenuGuard::new()?;
    let video_preview = video_preview_guard.handle();
    // The film's own row, above `Loop`: whether its own subtitle tracks are probed for and
    // copied out at all — a switch about a film's picture rather than a level, so it is a row
    // of `Preview Settings → Video` and the film's alone and not the sound's (see
    // `video_subtitles`). Its name is the engine's business rather than one cost for all three
    // (see `subtitles_label`).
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

    // And the sound kind's own: the same `Loop` row and a `Seek` row of its own, with the
    // `Pin Mode` submenu below them — where in a file a hovered sound starts as the `Seek`
    // row says, and where a *pinned* one does, under `Pin Mode` beside the rest of a pinned
    // sound's own rows. Both are renamed from the old `Volume` menu's `Audio Seek` and `Pin
    // Mode Audio Seek` because they sit under `Audio` now rather than under `Volume`
    // (see `pin_mode_audio_seek`). `Pin Mode` is listed below the kind's own rows, so the
    // settings a hovered sound plays by come before the ones only a pinned sound has.
    // The band a pinned sound's card grows under it is a row of its own kind: whether its camera
    // follows the file the walk stepped onto is read here rather than with the rows above, since
    // it is the band's answer and not a way a sound is played (see `append_playlist_menu`).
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

    // Add the "Text" submenu: the size and Markdown mode a text preview is
    // painted with. What a text preview *is* rather than what it shows — the scrollbar, the
    // selection and the keys that copy it — is the pin's business rather than a setting's: a
    // text preview pinned with the key becomes one to work in (see the pin in `preview_window`).
    let text_menu_guard = MenuGuard::new()?;
    let text_menu = text_menu_guard.handle();

    // Add the Theme submenu
    let theme = snap.theme;

    // The folder is read here rather than once at startup: the files these names
    // stand for are the user's to add to and to edit, and this is the moment they
    // are looking at them.
    text_theme::refresh_custom();
    let mut custom_themes = theme_files::names();
    custom_themes.truncate(MAX_TRAY_CUSTOM_THEMES);

    let theme_menu_guard = MenuGuard::new()?;
    let theme_menu = theme_menu_guard.handle();

    // A file theme that no longer loads is painted with the default — see
    // `text_theme::loaded` — so the default is what is marked while the name it
    // was chosen under stays in `config.ini`.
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
        // `&&` is how an item asks for a literal ampersand; one on its own
        // underlines the character after it instead of standing for itself.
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

    // Add the Font Size submenu, largest first: the steps a size can be picked
    // from, from the largest down to the smallest. A hand-edited size between these
    // steps simply matches none of them, which is why the values are read as
    // written.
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
    // The labels are built once and kept: `AppendMenuW` is handed a pointer, so the
    // wide strings have to outlive the call that lists them.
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

    // Add the Markdown submenu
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

    // Whether a page of HTML is drawn by the browser engine rather than shown as its markup.
    // The whole menu is built from the configuration each time it is opened, so this is read
    // here rather than kept between the click and the row.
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

    // The document kind's own half: what a *pinned* document does — whether the pin hands the
    // document to Chromium's own viewer at all, and, where it does, a rule, whose the keyboard is
    // once that viewer stands in the band, and whether a solo pin mode's fresh pin starts whole or
    // as the single page. A document is the one kind whose pin can be either a reader or a picture
    // of a page, and the top row is which (see `pdf_full_mode`); everything below the rule is about
    // the viewer, with `Full Mode in Solo Pin Mode` deciding whether that viewer is used when only a
    // hand-invoked pin can be raised (see `solo_pin_mode`).
    //
    // It hangs under `Document` rather than `PDF`: the rows govern every pin handed to the
    // viewer, and most of those files are not PDFs — an office document or a book an engine
    // converted whole opens in the same viewer from its cached PDF, while a PDF file is only
    // one of the documents it can hold, and `Ebook` is the name of the reader gate for the
    // pages this app reads itself rather than of the pin's document.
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
            // A row about whose the keyboard is is a row about a document nothing shows when the
            // viewer is switched off, so it goes grey rather than being a setting that answers
            // nothing (see `pdf_full_mode` and `pdf_autofocus`).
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
            // About the page the viewer would stand over, so it goes grey with Get Focused while
            // Full Mode is off: no pin starts whole then for the row to decide anything about.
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

    // The theme no longer hangs on the top menu beside the text preview it themes: it is
    // moved into `System`, between the two rows about this app's own place in the machine and
    // the ones about its file (see the `System` submenu below). The `theme_menu` it is built
    // in is filled out here, where the theme's own names are read, and hangs under `System`
    // below.

    // And the whole of it goes on the top menu below `Preview Types`, one row rather than
    // three: the kinds it holds are the three that have settings beyond whether they preview
    // at all, which is what `Preview Types` answers for them.
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        preview_settings_guard,
        &crate::lang::tr!("tray.preview_settings"),
    );

    let _ = AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Add the "Timing" submenu: whether the keyboard's turn holds the pointer back, how long
    // a hover waits before its preview opens, how long the same file is held off after its
    // preview was dismissed, and how long the pointer must be still before anything previews at
    // all. What the trigger key does is the `Preview Mode` submenu's now, above.
    let timing_menu_guard = MenuGuard::new()?;
    let timing_menu = timing_menu_guard.handle();

    // Whether the keyboard driving Explorer holds a parked pointer back instead of the file
    // under it previewing: the first row here, the one switch among the submenu's delays and
    // keys, and it is on where the app starts.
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

    // Add the "Hover Delay" submenu: how long the pointer rests on a file
    // before a preview is put up for it.
    let hover_delay_ms = snap.hover_delay_ms;
    let delay_menu = timing_delay_menu(ID_TRAY_DELAY_BASE, hover_delay_ms, DEFAULT_HOVER_DELAY_MS)?;
    let _ = append_translated_submenu(
        timing_menu,
        MF_STRING,
        delay_menu,
        &crate::lang::tr!("tray.hover_delay"),
    );

    // Add the Rehover Delay submenu: how long the same file waits before a preview of it
    // is put up again.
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

    // Add the Settling Delay submenu: how long the pointer must be still before a
    // preview may open for anything. It is what a hand crossing a list waits out before
    // the file it comes to rest on is answered, and 0 is that requirement switched off.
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

    // Add the "Placement" submenu: where a preview lands relative to the cursor or
    // the focused item.
    let placement_menu_guard = MenuGuard::new()?;
    let placement_menu = placement_menu_guard.handle();

    // Add the Position submenu: which side a preview takes. The two placements are one
    // setting shown two ways, so they carry a radio mark each.
    let follow_cursor = snap.follow_cursor;
    let position_menu_guard = MenuGuard::new()?;
    let position_menu = position_menu_guard.handle();

    // The two placements are one setting shown two ways, so the one it starts at carries
    // the default mark — read from that setting, which is what puts it on `Best Position`
    // while `follow_cursor` is false.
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

    // Add the Avoid submenu: how far a preview is kept off the item it is about —
    // nothing, the item's name alone, the name with the column it is drawn in, or
    // every column the item draws. The four are one setting, so they carry a radio
    // mark each.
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

    // Add the "Scaling" submenu below it: how large a preview of each kind is drawn,
    // rather than where it lands.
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

    // Add the Image, Video, Animated and Audio submenus: how large
    // a picture, a video, a frame that moves and a sound's card are
    // drawn. The three that hold a bitmap of the file are each at a
    // share of the display's fitted size or of the file's own size —
    // one builder serves all three, the shares are the same shares, and
    // so is what a click on one means — and the sound's card is at a
    // share of the display, through the builder the document scales
    // use, because a card holds nothing of the sound to take a share
    // of. Each is a submenu of its own because the sizes are settings
    // of their own: what does not move, what plays, what moves inside
    // its frame, and what is heard are four questions.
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

    // Add the Vector, Text, Ebook, Document, Font, Design and 3D submenus:
    // how much of the display each kind of document is drawn over, or
    // measured in. They sit beside the picture scales because they are
    // the same question about other kinds of preview, and each is a
    // submenu of its own because the answers are not the same answers:
    // a picture's percentage is of its own size, a document's is of the
    // display — and a document and a page do not start at the same
    // share of it either. A model is the last of them because a scene is
    // a picture an engine drew rather than a file with a size of its
    // own, so how much of the display to give it is a question of its
    // own.
    //
    // One of them covers both halves of the `Document` kind, since a page
    // the render engine drew is a page like any other: what the setting
    // answers is how much of the display one is given, whichever engine
    // drew it.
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
    // A model is the one kind of preview that is a picture an engine drew of
    // something rather than the file itself, so how much of the display to give it is
    // asked through the same builder the documents above use.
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

    // Add the "Information" submenu, between `Scaling` and `Background`: what each preview's
    // chrome says after the file's name (`Verbosity`, with a `Hover Preview` half and the pin's
    // old `Info` half now `Pin Mode`), then what chrome a hover preview wears (see
    // `append_information_menu` and `HoverChromeBar`).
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

    // Add the "Background" submenu: what a preview is drawn over, which is a question
    // a picture and a document answer differently — a picture's transparency is the
    // picture's, while a document is drawn on a page — so each of them has a half
    // of its own, listing the same backdrops.
    let image_background = snap.image_background;
    let vector_background = snap.vector_background;
    let html_background = snap.html_background;
    let font_background = snap.font_background;
    let dds_background = snap.dds_background;
    let design_background = snap.design_background;
    let background_menu_guard = MenuGuard::new()?;
    let background_menu = background_menu_guard.handle();

    // Each half is handed its own default, since the backdrops a half offers are not the same
    // ones everywhere: a picture, a drawing and a design document start at the squares, a
    // specimen, a page and a texture start at a page — and a texture is offered only the two
    // pages, a page all but the transparency. The submenu is named `Background` and each half
    // is named for the kind of preview it belongs to, so a half's label is the kind and
    // nothing else.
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

    // Add the "Volume" submenu, below `Background` and above `Performance`: what a film and a
    // sound are heard at, one half apiece, with each half's own two switches above its levels.
    // It is a block of its own rather than a row of either kind's half of `Preview Settings`
    // because the level is the whole of what a film and a sound answer the same way, and the
    // other rows of those halves — the film's subtitles, the loop, the pin's own — are not that
    // question at all (see `volume_menu`).
    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        volume_menu_guard,
        &crate::lang::tr!("tray.volume"),
    );

    // Add the "Performance" submenu: what the app costs while it is working — what it holds on to
    // between hovers, on disk and in memory, and what one file may be answered for. It is the block
    // above `Engine`, where the engines themselves are named: what is here is what is spent while
    // they work. Its two largest children are `Disk Cache` and `Memory`, which is the one
    // distinction that decides which of them a setting belongs under.
    let performance_menu_guard = MenuGuard::new()?;
    let performance_menu = performance_menu_guard.handle();

    // Add the "Disk Cache" submenu: what a preview's own *files* may cost between hovers — the
    // pages a document was drawn as, which are files under the temp folder; the pictures the
    // image converter developed a file into, which are files of their own beside those; and the
    // small subtitle files a film's own embedded tracks were copied into, font attachments
    // included, which is what makes a hover of such a film a read of a few dozen kilobytes rather
    // than a stream of the whole film — each of them listed largest first, with the size its own
    // cache starts at marked. What a preview holds in *memory* is under `Memory` below it.
    let image_cache_mb = snap.image_cache_mb;
    let document_cache_mb = snap.document_cache_mb;
    let image_disk_cache_mb = snap.image_disk_cache_mb;
    let general_disk_cache_mb = snap.general_disk_cache_mb;

    let disk_cache_menu_guard = MenuGuard::new()?;
    let disk_cache_menu = disk_cache_menu_guard.handle();

    // One sizes menu, built for whichever cache is asking: `AppendMenuW` is handed a pointer, so
    // the wide strings have to outlive the call that lists them, and each size's label says the
    // one thing that differs between the caches — the size its own cache starts at.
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

            // A size the menu does not offer — one a hand-edited `config.ini` asked for — leaves every
            // item unmarked rather than marking the nearest one.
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

    // The frames a decoded picture is shown as, which are held in RAM between hovers: the one
    // cache of the four that is not on disk, and the reason it is listed under `Memory` rather
    // than under `Disk Cache` beside the other three (see `memory_menu` below).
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

    // Add the "Memory" submenu, which is everything here that is spent in RAM rather than on
    // disk: the frames a decoded image is shown as, which are held between hovers; the ceiling
    // one hover may decode or read *for*; and the room a pinned picture's held run of frames is
    // given, which is what a hand on its track is shown a frame of without walking the file (see
    // `pin_index`). The two ceilings were one item — `Decode Budget` — until a run of frames
    // needed a room of its own, and the name stays with the ceiling it has always meant.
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

    // A ceiling the menu does not offer — one a hand-edited `config.ini` asked for — leaves every
    // item unmarked rather than marking the nearest one.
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

    // And the room a pinned picture's run of frames is given, as a submenu of its own beside the
    // ceiling: it is what a drag of an animated picture spends, and what a machine with less
    // memory to spare turns down first.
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

    // And the cache that is not a stack of frames at all: the pages that were parsed, the listings
    // an archive was walked for and the one picture the image converter develops for a preview too
    // large for the frame cache. One figure for the three, because the three are one question —
    // what a sweep of a folder leaves behind that is not a picture (see `others_cache`).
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

    // What is held in memory between hovers and what one file may be answered for drawn into: the
    // ceiling one hover may decode or read *for* first, then a rule, then the three rooms a preview
    // is *kept* in — the frames a decoded picture is shown as, the run a pinned picture's track
    // reads (see `pin_index`), and the caches that are not pictures at all: a parsed page, an
    // archive's listing and the one picture the image converter develops. The ceiling is first
    // because it decides whether a file is answered at all, which is the question a hand with a
    // machine that struggles reaches for first.
    let memory_menu_guard = MenuGuard::new()?;
    let memory_menu = memory_menu_guard.handle();

    // **The switch the three budgets below it are read with.** `Engine → Away Timer` is a clock
    // about Explorer being out of reach; with this on, the moment it runs out is the one the caches
    // under this submenu are given back at as well as the engines the timer has always let go. It
    // is the first row here because it is a rule about all of them rather than a size of one.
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

    // Add the "Explorer Poll" submenu: how often the loop looks at the
    // pointer's world while Explorer has focus. It is the app's own
    // rate rather than a hover's — the one number that trades how soon
    // a move is answered against what the app costs while it works —
    // which is why it is here and not with the delays a hover waits out.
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

    // Add the "Engine" submenu: which engine a preview is asked of, and how long each engine
    // this app starts is kept — the choice of engine where a kind of document has two of them,
    // one TTL for every Office engine and one apiece for the other applications this app
    // leaves running between hovers. It is the
    // block below `Performance`, which is about what those engines cost while they are up.
    let engine_menu_guard = MenuGuard::new()?;
    let engine_menu = engine_menu_guard.handle();

    // How long Explorer has to be out of reach before an engine set to `Away` is let go. It is
    // the first of the three blocks here, above the engine choices and the TTLs, because every
    // TTL submenu below ends at an `Away` item that this is the answer for: a time those offer
    // is what an engine given one is kept by, and this is what bounds the engines that are not
    // (see `app::afk`). It also reads as the one row of the three that is about the clock rather
    // than about an engine, so it is what the rest of the submenu is read against.
    append_afk_timer_menu(engine_menu, snap);

    // The timer above, the engines below.
    let _ = AppendMenuW(engine_menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Add the "Video Engine" and "Office Engine" submenus: which
    // engine each kind of document is asked of, where there is a
    // choice to make. They are the rows that name an engine, above the
    // block that says how long each engine this app starts is kept —
    // the applications they name are the ones those are about. Office is
    // the only kind with two engines to choose between; video has four,
    // of which `Best` is the machine's own answer.
    append_video_engine_menu(engine_menu, snap);
    append_office_engine_menu(engine_menu, snap);

    // Choices above, keeping times below. `Away Timer` bounds the engines kept by `Away`; the
    // TTLs below bound the ones given a time.
    let _ = AppendMenuW(engine_menu, MF_SEPARATOR, 0, PCWSTR::null());

    let office_idle = snap.office_engine_idle;

    // One TTL for both Office applications — Microsoft Office and LibreOffice —
    // picking a time here writes the one setting each of them is kept by.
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

    // And whether an update any check finds is put on without asking — but only where
    // `updates::the_app_is_idle` holds, so nothing of the user's is closed by it; what a check finds
    // over a pin or an open menu is owed until the screen is empty. It is greyed while the checks are
    // off rather than hidden: it is a question about a check that is not being made, and a switch
    // that is there and does nothing says why.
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

    // A separator, because the two rows above are what the app does about updates and the three
    // below are where it stands in the machine: what a logon starts, how it starts, and what an
    // elevated run hands over. Two different questions rather than one list.
    let _ = AppendMenuW(system_menu, MF_SEPARATOR, 0, PCWSTR::null());

    // Add "Run at Startup" with checkmark: what starts this app is the entry, and the two can be
    // made to differ from outside this app. **The entry is asked twice, because Windows keeps two
    // facts about it**: the value under `Run` is the entry, and the flag under `StartupApproved\\Run`
    // is whether a logon is allowed to run it — an entry turned off in Task Manager, or in
    // Settings → Apps → Startup, is a value that is there and starts nothing, and a checkmark
    // drawn from the value alone would be a yes on a machine where nothing happens. What is left of
    // that case is said in the label, since that entry is one click away from being put back.
    //
    // **Both mechanisms are asked, because a logon can start this app two ways.** The `Run` value is
    // the ordinary one; the scheduled task is the elevated one, and which of them a machine carries
    // is the answer to whether `Run as Administrator` is in effect (see `app::startup::machine`).
    let machine = startup::machine();
    let started = machine.started();
    let entry_present = machine.entry_present;
    let startup_enabled = started.runs();
    let elevated_start = started == startup::Started::Task;
    let via_task = elevated_start || (!machine.entry_present && machine.task_present);
    // And the mark the row writes on the file itself, which is the half a logon never goes through: a
    // launch of the executable reads *Run this program as an administrator* and nothing else, so the
    // row reads as on wherever that mark is there — including where a hand set it in Windows' own
    // properties. It is also the one state this app cannot undo from here: Windows never starts a
    // `Run` value whose file carries it, so an entry beside that mark is a machine whose startup has
    // to be the task instead, which is what the row above says.
    let startup_elevated = machine.compat_elevation();
    let flags = MF_STRING
        | if startup_enabled {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };

    // The mark alone is not a startup: with `Run as Administrator` on and `Run at Startup` off the
    // file asks for elevation on every launch and nothing starts at a logon, which is the plain row
    // rather than a mechanism it has not been given yet. Where an entry is there under that mark the
    // label says what has to replace it, because a `Run` value under it starts nothing.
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

    // And the one row under it: whether the logon that starts this app starts it **elevated**.
    //
    // **It is drawn from the machine rather than from the file**, the same way the row above it is:
    // a scheduled task with the highest run level that names this copy is the answer, and a task
    // somebody disabled, or one naming another copy, is not — so a checkmark here is a machine that
    // will raise this app's token at the next logon, and nothing else is. The compatibility mark on
    // the file is read as the same request, because it is the same request: Windows honours it for
    // every launch that is not a `Run` value, and where it is set the row reads as on and the
    // startup entry is a task rather than a value (see `app::startup::elevated_start_wanted`).
    //
    // It is **not** greyed while `Run at Startup` is off: elevation at a logon with nothing to start
    // at a logon is a choice with no effect yet rather than one with no meaning, and the file keeps
    // it until the row above it is turned on — which is when the prompt a task costs is raised.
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

    // And what this app does with the programs it hands a file over to while it is elevated.
    //
    // **Off is the safe side, and it is what a machine starts on.** An elevated copy's children
    // inherit its elevated token, and an ordinary program that inherits one is a program running as
    // administrator that nobody was prompted for — a browser, a media player, whatever an
    // association points at. Off, every hand-off is started through the Shell's own unelevated
    // token instead, and `winget` installs into this user's profile rather than into whichever
    // administrator the elevated token belongs to (see `app::hand_off`). On, children are started
    // as they always were, which is what the warning in the label is for.
    //
    // It is greyed while the app is not running elevated and the rows above it ask for nothing: a
    // switch about what an elevated copy does with its children is a switch with nothing to say
    // there. The two that ask are this process's own token and `Run as Administrator` above it.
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

    // The language, and the theme, between two separators of their own: the app's own words and
    // the chrome's own look rather than a text setting, which is what the theme was a row of the
    // top menu beside the text preview for. They sit here because the two rows above are the app's
    // own place in the machine and the two below are its own file, and neither the look nor the
    // words are about how anything is drawn — they are the app's own, so they belong with the
    // rows about the app. Language first: it is the row a user who cannot read this text is
    // looking for.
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

    // The configuration's own file: it opens with the default app for it,
    // and no one is asked first.
    append_labeled_item(
        system_menu,
        MF_STRING,
        ID_TRAY_OPEN_CONFIG,
        &crate::lang::tr!("tray.open_config"),
    );

    // What each of the two would change, which is also the answer to whether it is offered:
    // a reset with nothing behind it is greyed rather than shown as a click that would do
    // nothing, and the question it asks is the difference counted here.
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

    // The `Restore Pin Mode Window` row under the separator above `System`, and only while a pin
    // is actually alive: clicking it brings the pin's window back over everything, whether it was
    // put away as a bubble, minimized into the taskbar, or left standing under the program the
    // user moved on to. A row that is there with no pin to restore would be a click that does
    // nothing, so it is not appended at all — and `the_pin_is_up` is the seam's published answer
    // rather than the tray's own, which is what makes a pin a detached window of its own count as
    // alive (see `ID_TRAY_PIN_RESTORE`).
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

    // Add Exit
    append_labeled_item(
        menu,
        MF_STRING,
        ID_TRAY_EXIT,
        &crate::lang::tr!("tray.exit"),
    );

    Some(())
}

/// The `Language` submenu under `System`: the languages this run read at its start — the baked
/// ones and the files the folder holds — as one radio group with Windows' own language first,
/// then the rows that act on the folder rather than pick from it.
///
/// **A row is labelled the language's own way.** Each file carries a `_name` in its own script
/// (`日本語`) beside the code the setting is written as (`ja-JP`), so a language is found without
/// first reading the language the menu is being shown in. A file that could not be read says so
/// on its own row — the language is still listed, and the baked file of it answers while the
/// mistake is looked at.
///
/// The mark is drawn from the locale really in force: a setting that names no file marks English,
/// the way an unreadable theme's name marks the default theme, while the `System Default` row names
/// what Windows' own language resolved to.
unsafe fn populate_language_menu(menu: HMENU) {
    let setting = crate::lang::setting();
    let resolved = crate::lang::resolved();
    let locales = crate::lang::locales();

    let system_chosen =
        setting.trim().is_empty() || setting.eq_ignore_ascii_case(crate::lang::SYSTEM);
    let checked_id = if system_chosen {
        ID_TRAY_LANGUAGE_SYSTEM
    } else {
        let index = locales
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

    let mut listed = Vec::with_capacity(locales.len());
    for (index, locale) in locales.iter().enumerate() {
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
        (ID_TRAY_LANGUAGE_BASE + locales.len().saturating_sub(1) as u16) as u32,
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

    // The two rows about the folder's own file for the language in force: offered only where
    // there is such a file to act on, and the merge's label carries how many keys it would add so
    // that the row says what pressing it does before it is pressed.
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

/// What the `Subtitles` row is called: `Subtitles (MPV)` where mpv is the engine that will play —
/// the pick itself, or `Best` on a machine that has mpv to prefer — and the words the row has
/// always carried for every other answer, because there the app is the one probing a film and
/// copying a track out of it.
///
/// mpv shows a film's own tracks and the `.srt` beside it by itself, so under it the row is not
/// allowed to claim work that is not done. Whether mpv is here is handed in rather than asked
/// here, the way the route's own preference is handed its answers (see
/// `video_hw::resolve_video_engine`), so that both answers are read on this machine's terms.
///
/// shortcut: the configured engine, not the file being hovered; upgrade if a per-file label is ever wanted
pub(super) fn subtitles_label(engine: VideoEngine, mpv_installed: bool) -> String {
    let mpv_plays = engine == VideoEngine::Mpv || (engine == VideoEngine::Best && mpv_installed);

    if mpv_plays {
        crate::lang::tr!("tray.subtitles_mpv")
    } else {
        crate::lang::tr!("tray.subtitles_expensive")
    }
}
