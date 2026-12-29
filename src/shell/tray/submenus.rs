//! One builder per submenu, and the words each of its items is written as.
//!
//! A submenu that is built by the same function as its neighbours is a submenu whose ids
//! come out of the same shape: a base plus the position the choice was listed at, against a
//! table of the choices. What each one offers is therefore the whole of what the setting
//! holds, and a value a hand-edited `config.ini` asks for that is not one of them is shown
//! with nothing marked rather than rounded to the nearest - which is why each builder takes
//! the setting it marks rather than reading it, and why each table is named for the setting
//! it belongs to (see `tray::ids`).
//!
//! The `*_at` functions are the other half of the same arrangement: the value an id stands
//! for, so a click selects what its item named. An id past the last item the menu offered is
//! one that is not there, and selects nothing.

use super::commands::open_link;
use super::ids::{
    AFK_TIMER_CHOICES_SECS, ART_CRAFT_ENGINES, AUDIO_SCALE_CHOICES, AUDIO_SEEK_CHOICES,
    AVOID_CHOICES, BACKGROUND_CHOICES, BITMAP_SCALE_CHOICES, DDS_BACKGROUND_CHOICES,
    DOCUMENT_SCALE_CHOICES, ENGINE_IDLE_CHOICES, HTML_BACKGROUND_CHOICES, ID_TRAY_AFK_TIMER_BASE,
    ID_TRAY_ARTCRAFT_ENABLED, ID_TRAY_ARTCRAFT_PATH_BASE, ID_TRAY_AUDIO_SEEK_BASE,
    ID_TRAY_CODEC_BASE, ID_TRAY_ENGINE_OFFICE_MS, ID_TRAY_FFMPEG_PATH_BASE,
    ID_TRAY_HOVER_CHROME_BAR, ID_TRAY_HOVER_CHROME_BAR_NONE, ID_TRAY_HOVER_CHROME_BAR_TRANSPARENT,
    ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED, ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE,
    ID_TRAY_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE, ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE,
    ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE, ID_TRAY_HOVER_INFO_STANDARD,
    ID_TRAY_HOVER_INFO_VERBOSE, ID_TRAY_INSTALL_BASE, ID_TRAY_METADATA_C2PA, ID_TRAY_METADATA_EXIF,
    ID_TRAY_METADATA_ICC, ID_TRAY_METADATA_IPTC, ID_TRAY_METADATA_MAKER_NOTES,
    ID_TRAY_METADATA_XMP, ID_TRAY_MPV_BASE, ID_TRAY_OFFICE_FALLBACK_BASE, ID_TRAY_OFFICE_PATH_BASE,
    ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU, ID_TRAY_PIN_INFO_FILENAME_ONLY, ID_TRAY_PIN_INFO_STANDARD,
    ID_TRAY_PIN_INFO_VERBOSE, ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE, ID_TRAY_PIN_NAV_AUDIO_ALL,
    ID_TRAY_PIN_NAV_AUDIO_CATEGORY, ID_TRAY_PIN_NAV_IMAGE_ALL, ID_TRAY_PIN_NAV_IMAGE_CATEGORY,
    ID_TRAY_PIN_NAV_OTHERS_ALL, ID_TRAY_PIN_NAV_OTHERS_CATEGORY, ID_TRAY_PIN_NAV_VIDEO_ALL,
    ID_TRAY_PIN_NAV_VIDEO_CATEGORY, ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY,
    ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE, ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP,
    ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY, ID_TRAY_PIN_SHORTCUTS_PRIORITIZE,
    ID_TRAY_VIDEO_ENGINE_BASE, ID_TRAY_VIDEO_ENGINE_FALLBACK, OFFICE_FALLBACK_CHOICES,
    OFFICE_PATH_ENGINES, OFFICE_PATH_ITEMS, PIN_END_OF_FILE_CHOICES, TICK_CHOICES_MS,
    TIMING_DELAY_CHOICES_MS, VIDEO_ENGINE_CHOICES, ZOOM_BACKGROUND_CHOICES,
};

use crate::app::dialogs;
use crate::app::winget;
use crate::config::config::{
    AppConfig, AudioSeek, AvoidMode, EngineIdle, HoverChromeBar, HoverInfoMode, InfoPanelMode,
    InfoPanelPosition, InfoPanelStyle, OfficeEngine, OfficeFallback, PinEndOfFile, PinInfoMode,
    PinMinimizeTo, PinNavFileTypes, PinOutOfFocus, PinScalingMode, PinShortcutsMode, PreviewMode,
    PreviewScale, ToggleKeyTarget, TransparentBackground, VideoEngine, DEFAULT_AFK_TIMER_SECS,
    DEFAULT_ANIMATED_WEBP_BUDGET_MB, DEFAULT_AUDIO_SEEK, DEFAULT_AVOID_MODE,
    DEFAULT_DECODE_BUDGET_GB, DEFAULT_HOVER_CHROME_BAR, DEFAULT_HOVER_INFO_MODE,
    DEFAULT_INFO_PANEL_POSITION, DEFAULT_OFFICE_ENGINE, DEFAULT_PIN_INFO_MODE,
    DEFAULT_PIN_MINIMIZE_TO, DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
    DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN, DEFAULT_PIN_MODE_AUDIO_SEEK,
    DEFAULT_PIN_NAV_AUDIO, DEFAULT_PIN_NAV_IMAGE, DEFAULT_PIN_NAV_OTHERS, DEFAULT_PIN_NAV_VIDEO,
    DEFAULT_PIN_OUT_OF_FOCUS, DEFAULT_PIN_SCALING_MODE, DEFAULT_PIN_SHORTCUTS_MODE,
    DEFAULT_TICK_MS, DEFAULT_VIDEO_ENGINE,
};
use crate::engines::cli_office_render;
use crate::engines::libreoffice_render;
use crate::formats::codecs::{self, Row};
use std::path::{Path, PathBuf};
use windows::core::PCWSTR;
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CheckMenuItem, CheckMenuRadioItem, CreatePopupMenu, DestroyMenu, GetMenuItemCount,
    HMENU, MENU_ITEM_FLAGS, MFT_RADIOCHECK, MF_BYCOMMAND, MF_BYPOSITION, MF_CHECKED, MF_ENABLED,
    MF_GRAYED, MF_POPUP, MF_SEPARATOR, MF_STRING, MF_UNCHECKED,
};

/// The mark a row of a menu where exactly one answer is in force carries instead of the tick:
/// the disc every other mark in this app's own menus is (see `pin_chrome::MenuMark::Bullet`),
/// and what says a row is a choice rather than a switch.
///
/// The platform names the bit as an item-*type* one while `AppendMenuW` is handed the flags',
/// which is the two the same number.
/// RAII owner for an unattached Win32 `HMENU`; destroys on drop unless attached to a parent menu.
pub(super) struct MenuGuard(Option<HMENU>);

impl MenuGuard {
    pub(super) fn new() -> Option<Self> {
        unsafe { CreatePopupMenu().ok() }.map(|h| Self(Some(h)))
    }

    pub(super) fn handle(&self) -> HMENU {
        self.0.unwrap_or_default()
    }

    pub(super) fn append_to(
        mut self,
        parent: HMENU,
        flags: MENU_ITEM_FLAGS,
        label: PCWSTR,
    ) -> bool {
        let Some(menu) = self.0 else {
            return false;
        };
        if unsafe { AppendMenuW(parent, flags | MF_POPUP, menu.0 as usize, label).is_ok() } {
            self.0 = None;
            true
        } else {
            false
        }
    }
}

/// A menu label as the wide, NUL-terminated text `AppendMenuW` takes. The buffer lives for the
/// call it is made for and no longer: the function copies what it is handed, so nothing outlives
/// the call that needs it.
pub(super) fn wide_text(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}

/// Append a submenu whose title is translated text. The title is encoded for the call alone —
/// `AppendMenuW` copies it — and the guard is consumed by the popup it hands over, the way
/// `MenuGuard::append_to` consumes it.
pub(super) fn append_translated_submenu(
    parent: HMENU,
    flags: MENU_ITEM_FLAGS,
    guard: MenuGuard,
    title: &str,
) -> bool {
    // Escaped the way `append_labeled_item` escapes a row's label: a `&` in a translated title is
    // an ampersand, not a mnemonic.
    let wide = wide_text(&title.replace('&', "&&"));
    guard.append_to(parent, flags, PCWSTR(wide.as_ptr()))
}

impl Drop for MenuGuard {
    fn drop(&mut self) {
        if let Some(menu) = self.0.take() {
            unsafe {
                let _ = DestroyMenu(menu);
            }
        }
    }
}

pub(super) const MF_RADIOCHECK: MENU_ITEM_FLAGS = MENU_ITEM_FLAGS(MFT_RADIOCHECK.0);

/// One `Timing` submenu: an item per delay the setting offers, in the order the table
/// lists them, with the delay the setting is on checked and the one it starts at marked
/// as the default — which is read from the settings rather than written into the labels,
/// so a delay that becomes a default, or stops being one, moves the mark with it.
///
/// The three submenus differ only in what they select, so they are built here rather
/// than one by one: they list the same delays, and a delay added to the table is one
/// every one of them offers.
pub(super) fn timing_delay_menu(
    base_id: u16,
    selected_ms: u64,
    default_ms: u64,
) -> Option<MenuGuard> {
    let menu_guard = MenuGuard::new()?;
    let menu = menu_guard.handle();

    for (index, delay_ms) in TIMING_DELAY_CHOICES_MS.iter().enumerate() {
        let flags = MF_STRING
            | if *delay_ms == selected_ms {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            };
        let label = crate::lang::trf!("tray.ms", value => delay_ms.to_string());

        append_labeled_item(
            menu,
            flags,
            base_id + index as u16,
            &default_label(&label, *delay_ms == default_ms),
        );
    }

    Some(menu_guard)
}

/// A label with the item the setting starts at marked as the default.
///
/// Every value menu in this tray says two things: which of its items the setting is on,
/// which is the check or radio mark, and which of them a setting nobody has changed would
/// be. The second is not written into the words — a `(Default)` typed into a label is a
/// mark that goes stale the next time the default moves, and a default is a thing this app
/// has moved more than once — so it is derived here from the value the setting itself
/// starts at, which is the `DEFAULT_*` constant every menu hands in.
pub(super) fn default_label(label: &str, is_default: bool) -> String {
    if is_default {
        crate::lang::trf!("tray.default", label => label)
    } else {
        label.to_string()
    }
}

/// Append one item whose label is built rather than written into the code, which is what a
/// label carrying a default mark is: the text is encoded here and handed over, and the
/// buffer outlives the call it is handed to.
pub(super) fn append_labeled_item(menu: HMENU, flags: MENU_ITEM_FLAGS, id: u16, label: &str) {
    // `&&` is how an item asks for a literal ampersand; one on its own underlines the character
    // after it instead of standing for itself. Every label handed in here is escaped the same way
    // — the one place the text is encoded — since a translated word or a language's own name may
    // hold an `&` the user never meant as a shortcut.
    let escaped = label.replace('&', "&&");
    let label: Vec<u16> = escaped.encode_utf16().chain(std::iter::once(0)).collect();

    let _ = unsafe { AppendMenuW(menu, flags, id as usize, PCWSTR(label.as_ptr())) };
}

/// What a cache size is called in the menu: the size, with the one the cache starts
/// at marked as the default — the caches do not all start at the same one, which is
/// why the default is passed in rather than written into the label. A size that is a
/// whole number of gigabytes is named in them, so the sizes past a gigabyte read as
/// `4 GB` and `128 GB` rather than as the megabytes they are.
pub(super) fn cache_size_label(megabytes: u32, default_mb: u32) -> String {
    let label = if megabytes >= 1024 && megabytes.is_multiple_of(1024) {
        crate::lang::trf!("tray.gb", value => (megabytes / 1024).to_string())
    } else {
        crate::lang::trf!("tray.mb", value => megabytes.to_string())
    };

    default_label(&label, megabytes == default_mb)
}

/// What a pin key setting is called in the menu's `Enable` row: each alternative is named
/// with its first letter capitalized, so `mouse3,space` reads as `Mouse3, Space`.
pub(super) fn pin_key_label(pin_key: &str) -> String {
    pin_key
        .split(',')
        .map(|part| {
            let part = part.trim();
            let mut chars = part.chars();
            match chars.next() {
                Some(first) => first.to_uppercase().chain(chars).collect::<String>(),
                None => String::new(),
            }
        })
        .collect::<Vec<_>>()
        .join(", ")
}

/// What the preview switch's row is called: its name with the key that throws it, so the
/// shortcut is visible where the setting it changes is.
pub(super) fn enable_preview_label(toggle_key: &str) -> String {
    crate::lang::trf!("tray.enable_preview", key => pin_key_label(toggle_key))
}

/// The label a `Decode Budget → Ceiling` item carries: the ceiling it stands for, in the
/// unit that reads best for it, with the one the app starts at marked. It is named for what it
/// bounds — the ceiling on one hover's read or decode — because the submenu it is listed under
/// holds a setting about what is kept as well (see `animated_webp_budget_label`).
pub(super) fn decode_budget_label(gigabytes: f32) -> String {
    let label = if gigabytes < 1.0 {
        crate::lang::trf!("tray.mb", value => ((gigabytes * 1024.0).round() as u32).to_string())
    } else {
        crate::lang::trf!("tray.gb", value => gigabytes.to_string())
    };

    default_label(&label, gigabytes == DEFAULT_DECODE_BUDGET_GB)
}

/// The label a `Memory → Animated Image` item carries: the room it gives a pinned picture's
/// held run of frames, in megabytes, with the one the app starts at marked.
pub(super) fn animated_webp_budget_label(megabytes: u32) -> String {
    let label = if megabytes >= 1024 {
        crate::lang::trf!("tray.gb", value => (megabytes / 1024).to_string())
    } else {
        crate::lang::trf!("tray.mb", value => megabytes.to_string())
    };

    default_label(&label, megabytes == DEFAULT_ANIMATED_WEBP_BUDGET_MB)
}

/// The `Avoid` submenu: how far a preview is kept off the item it is about, with the
/// way the setting is on marked.
pub(super) fn append_avoid_menu(parent: HMENU, title: &str, base: u16, avoid_mode: AvoidMode) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // The labels are kept for as long as the menu is being filled out, for the same
    // reason the backdrop labels are: `AppendMenuW` is handed a pointer, so the wide
    // strings have to outlive the call that lists them.
    let labels: Vec<Vec<u16>> = AVOID_CHOICES
        .iter()
        .map(|mode| {
            avoid_label(*mode)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, label) in labels.iter().enumerate() {
        let _ = unsafe {
            AppendMenuW(
                menu,
                MF_STRING,
                (base + index as u16) as usize,
                PCWSTR(label.as_ptr()),
            )
        };
    }

    // One of the ways is the setting, so one of them carries the radio mark; a way the
    // menu does not list is marked by nothing rather than by the wrong one.
    if let Some(index) = AVOID_CHOICES.iter().position(|mode| *mode == avoid_mode) {
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                base as u32,
                (base + AVOID_CHOICES.len() as u16 - 1) as u32,
                (base + index as u16) as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, title);
}

/// What a way of keeping a preview off an item is called in the menu: the words the
/// tray lists it under, with the way this setting starts at marked as the default.
/// The submenu is the `Avoid` one, so each way is named for itself rather than
/// prefixed with the question it answers.
pub(super) fn avoid_label(mode: AvoidMode) -> String {
    let label = match mode {
        AvoidMode::Off => crate::lang::tr!("tray.avoid.off"),
        AvoidMode::Filename => crate::lang::tr!("tray.avoid.filename"),
        AvoidMode::FilenameColumn => crate::lang::tr!("tray.avoid.filename_column"),
        AvoidMode::Details => crate::lang::tr!("tray.avoid.details"),
    };

    default_label(&label, mode == DEFAULT_AVOID_MODE)
}

/// The `Update Preview` submenu's own row: whether a pin that is up is shown
/// the file the user picks next — the one the pointer clicks, or the one the
/// keyboard selects — named for what it follows rather than for that it is on.
/// The row is built in `menus`, where the pin's own submenus are, and the
/// words are kept here with every other label so that what a row is called is
/// asserted in one place (see `tests`).
pub(super) fn pin_update_label() -> String {
    crate::lang::tr!("tray.follow_selection")
}

/// What a **Preview Mode** answer is called: what the run shows at all, before either gate under
/// it is asked. The default carries its mark the way every other default row in this menu does,
/// whether it is the answer in force or not (see `PreviewMode`). The `Pin Mode Only` answer's
/// row is named in full by `pin_only_mode_label`, which adds the pin key to this name.
pub(super) fn preview_mode_label(mode: PreviewMode) -> String {
    match mode {
        PreviewMode::Both => crate::lang::tr!("tray.preview_mode.both"),
        PreviewMode::HoverPromotion => crate::lang::tr!("tray.preview_mode.hover_promotion"),
        PreviewMode::HoverOnly => crate::lang::tr!("tray.preview_mode.hover_only"),
        PreviewMode::PinOnly => crate::lang::tr!("tray.preview_mode.pin_only"),
    }
}

/// What the toggle key's target is called: the modes of the *gate after the mode* — what one
/// press of the key turns on and off under whichever mode is standing (see `ToggleKeyTarget`).
pub(super) fn toggle_key_target_label(target: ToggleKeyTarget) -> String {
    match target {
        ToggleKeyTarget::Both => crate::lang::tr!("tray.toggle_target.both"),
        ToggleKeyTarget::HoverOnly => crate::lang::tr!("tray.toggle_target.hover_only"),
        ToggleKeyTarget::PinOnly => crate::lang::tr!("tray.toggle_target.pin_only"),
    }
}

/// The **Toggle Key** submenu's own label, naming the key it is about the way **Enable Preview**
/// and **Trigger Key** name theirs.
pub(super) fn toggle_key_menu_label(toggle_key: &str) -> String {
    crate::lang::trf!("tray.toggle_key", key => pin_key_label(toggle_key))
}

/// The **Preview Mode** submenu's **Pin Mode Only** row, naming the key that takes a pin up
/// the way **Toggle Key** and **Enable Preview** name theirs: the alternatives `pin_key`
/// holds, each named as `pin_key_label` names them, with the keyboard alternatives first and
/// the mouse buttons after them, so the default `mouse3,space` reads as
/// `Pin Mode Only (Space, Mouse3)`. A setting holding no alternative at all names no key,
/// and the row is plain `Pin Mode Only` rather than `Pin Mode Only ()`. The top-level
/// **Pin Mode** row above it names no key.
pub(super) fn pin_only_mode_label(pin_key: &str) -> String {
    match pin_key_alternatives(pin_key) {
        Some(keys) => crate::lang::trf!("tray.pin_only_with_key", keys => keys),
        None => crate::lang::tr!("tray.pin_only"),
    }
}

/// The pin key setting's alternatives as one menu row names them: the keyboard alternatives
/// first and the mouse buttons after them, each spelled the way `pin_key_label` spells it, so
/// the default `mouse3,space` reads `Space, Mouse3`. `None` where the setting holds no
/// alternative at all.
fn pin_key_alternatives(pin_key: &str) -> Option<String> {
    let mut keyboard: Vec<&str> = Vec::new();
    let mut mouse: Vec<&str> = Vec::new();
    for alternative in pin_key.split(',') {
        let alternative = alternative.trim();
        if alternative.is_empty() {
            continue;
        }
        // The last key of an alternative is its main key (see `key_binding`), so it is the
        // one that says whether the alternative is a mouse button or a key: `ctrl+mouse4`
        // is a mouse alternative and `mouse3+space` a keyboard one.
        let main = alternative.rsplit('+').next().unwrap_or(alternative).trim();
        if main.to_ascii_lowercase().starts_with("mouse") {
            mouse.push(alternative);
        } else {
            keyboard.push(alternative);
        }
    }
    let alternatives: Vec<&str> = keyboard.into_iter().chain(mouse).collect();
    if alternatives.is_empty() {
        return None;
    }
    Some(pin_key_label(&alternatives.join(",")))
}

/// What the `Shortcuts` submenu is called: its name with the pin key the setting holds, named
/// the way `Pin Mode Only` names it — `Shortcuts (Space, Mouse3)` — and plain `Shortcuts`
/// where the setting holds no alternative at all.
pub(super) fn pin_shortcuts_menu_label(pin_key: &str) -> String {
    match pin_key_alternatives(pin_key) {
        Some(keys) => crate::lang::trf!("tray.shortcuts_with_key", keys => keys),
        None => crate::lang::tr!("tray.shortcuts"),
    }
}

/// What the two walks a pin's own **Previous** and **Next** take are called:
/// every file this build can preview, or only the files of the kind of the
/// pinned one.
pub(super) fn pin_nav_label(types: PinNavFileTypes) -> String {
    match types {
        PinNavFileTypes::All => crate::lang::tr!("tray.pin_nav.all"),
        PinNavFileTypes::Category => crate::lang::tr!("tray.pin_nav.category"),
    }
}

/// One `Navigation` anchor submenu: the two walks a pin anchored on this kind of
/// file takes, with the one the setting is on checked and the one it starts at marked.
fn append_pin_nav_anchor(
    parent: HMENU,
    title: &str,
    all_id: u16,
    category_id: u16,
    selected: PinNavFileTypes,
    default: PinNavFileTypes,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();
    append_labeled_item(
        menu,
        MF_STRING
            | if selected == PinNavFileTypes::All {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            },
        all_id,
        &default_label(
            &pin_nav_label(PinNavFileTypes::All),
            default == PinNavFileTypes::All,
        ),
    );
    append_labeled_item(
        menu,
        MF_STRING
            | if selected == PinNavFileTypes::Category {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            },
        category_id,
        &default_label(
            &pin_nav_label(PinNavFileTypes::Category),
            default == PinNavFileTypes::Category,
        ),
    );
    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, title);
}

/// The `Navigation` submenu: four anchors — Image, Video, Audio, Others, in menu order — each
/// with its own All/Same Category pair. The walk is anchored on the first file pinned, so a
/// video walks videos while a document walks end to end (see `nav_mode_for`).
pub(super) fn append_pin_nav_menu(
    parent: HMENU,
    image: PinNavFileTypes,
    video: PinNavFileTypes,
    audio: PinNavFileTypes,
    others: PinNavFileTypes,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();
    append_pin_nav_anchor(
        menu,
        &crate::lang::tr!("kind.image"),
        ID_TRAY_PIN_NAV_IMAGE_ALL,
        ID_TRAY_PIN_NAV_IMAGE_CATEGORY,
        image,
        DEFAULT_PIN_NAV_IMAGE,
    );
    append_pin_nav_anchor(
        menu,
        &crate::lang::tr!("kind.video"),
        ID_TRAY_PIN_NAV_VIDEO_ALL,
        ID_TRAY_PIN_NAV_VIDEO_CATEGORY,
        video,
        DEFAULT_PIN_NAV_VIDEO,
    );
    append_pin_nav_anchor(
        menu,
        &crate::lang::tr!("kind.audio"),
        ID_TRAY_PIN_NAV_AUDIO_ALL,
        ID_TRAY_PIN_NAV_AUDIO_CATEGORY,
        audio,
        DEFAULT_PIN_NAV_AUDIO,
    );
    append_pin_nav_anchor(
        menu,
        &crate::lang::tr!("tray.others"),
        ID_TRAY_PIN_NAV_OTHERS_ALL,
        ID_TRAY_PIN_NAV_OTHERS_CATEGORY,
        others,
        DEFAULT_PIN_NAV_OTHERS,
    );
    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.navigation"),
    );
}

/// What the `QoL` submenu's one row is called: named for the click it changes, which is
/// the whole of what turning it on changes — `Ctrl`+right-click asks for the menu either way.
pub(super) fn pin_ctrl_right_click_menu_label() -> String {
    crate::lang::tr!("tray.pin_ctrl_right_click")
}

/// The `QoL` submenu: small quarters of a pin's own hand that are a taste rather than a
/// behaviour, hung under `Pin Mode` below `Minimize`. Its one row for now: whether a
/// plain right-click on a pin navigates — left ninth back, right ninth on, middle
/// maximized and back — with the menu asked for by `Ctrl`+right-click instead.
pub(super) fn append_pin_qol_menu(parent: HMENU, ctrl_right_click_menu: bool) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();
    append_labeled_item(
        menu,
        MF_STRING
            | if ctrl_right_click_menu {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU,
        &pin_ctrl_right_click_menu_label(),
    );
    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, &crate::lang::tr!("tray.qol"));
}

/// What one `Info` mode row is called, with the answer the app starts at marked as the default
/// (see `default_label` and `PinInfoMode`).
pub(super) fn pin_info_mode_label(mode: PinInfoMode) -> String {
    let label = match mode {
        PinInfoMode::FilenameOnly => crate::lang::tr!("tray.info.filename_only"),
        PinInfoMode::Standard => crate::lang::tr!("tray.info.standard"),
        PinInfoMode::Verbose => crate::lang::tr!("tray.info.verbose"),
    };

    default_label(&label, mode == DEFAULT_PIN_INFO_MODE)
}

/// The rows of the `Verbosity -> Pin Mode` submenu: how much a pinned window's caption says
/// after the file's name. Its three rows are one radio group: `Filename Only`, the caption as it
/// has always been; `Standard` (the default), the file's kind, size and own shape; and `Verbose`,
/// those and the more the file states about itself (see `PinInfoMode`).
fn append_pin_info_rows(menu: HMENU, mode: PinInfoMode) {
    for (choice, id) in [
        (PinInfoMode::FilenameOnly, ID_TRAY_PIN_INFO_FILENAME_ONLY),
        (PinInfoMode::Standard, ID_TRAY_PIN_INFO_STANDARD),
        (PinInfoMode::Verbose, ID_TRAY_PIN_INFO_VERBOSE),
    ] {
        append_labeled_item(menu, MF_STRING, id, &pin_info_mode_label(choice));
    }
    let _ = unsafe {
        CheckMenuRadioItem(
            menu,
            ID_TRAY_PIN_INFO_FILENAME_ONLY as u32,
            ID_TRAY_PIN_INFO_VERBOSE as u32,
            match mode {
                PinInfoMode::FilenameOnly => ID_TRAY_PIN_INFO_FILENAME_ONLY as u32,
                PinInfoMode::Standard => ID_TRAY_PIN_INFO_STANDARD as u32,
                PinInfoMode::Verbose => ID_TRAY_PIN_INFO_VERBOSE as u32,
            },
            MF_BYCOMMAND.0,
        )
    };
}

/// What one hover verbosity row is called, with the answer the app starts at marked as the
/// default (see `default_label` and `HoverInfoMode`).
pub(super) fn hover_info_mode_label(mode: HoverInfoMode) -> String {
    let label = match mode {
        HoverInfoMode::Standard => crate::lang::tr!("tray.info.standard"),
        HoverInfoMode::Verbose => crate::lang::tr!("tray.info.verbose"),
        HoverInfoMode::ExtremelyDetailed => crate::lang::tr!("tray.info.extremely_detailed"),
    };

    default_label(&label, mode == DEFAULT_HOVER_INFO_MODE)
}

/// What one hover chrome style row is called, with the answer the app starts at marked as the
/// default (see `default_label` and `HoverChromeBar`). The info panel's own settings are listed
/// in its submenu instead, so the panel style answers the submenu's own label here.
pub(super) fn hover_chrome_bar_label(bar: HoverChromeBar) -> String {
    match bar {
        HoverChromeBar::ChromeBar => default_label(
            &crate::lang::tr!("tray.information.chrome_bar"),
            bar == DEFAULT_HOVER_CHROME_BAR,
        ),
        HoverChromeBar::ChromeBarTransparent => default_label(
            &crate::lang::tr!("tray.information.chrome_bar_transparent"),
            bar == DEFAULT_HOVER_CHROME_BAR,
        ),
        HoverChromeBar::InfoPanel => crate::lang::tr!("tray.information.info_panel"),
        HoverChromeBar::None => default_label(
            &crate::lang::tr!("tray.information.none"),
            bar == DEFAULT_HOVER_CHROME_BAR,
        ),
    }
}

/// What one `Info Panel` arrangement row is called (see `InfoPanelMode`). None of the modes is
/// the app's starting answer — the default is `None`, which is a top-level row of `Information`
/// rather than a panel mode — so none carries the default mark.
pub(super) fn info_panel_mode_label(mode: InfoPanelMode) -> String {
    match mode {
        InfoPanelMode::SingleLine => {
            crate::lang::tr!("tray.information.info_panel_single_line")
        }
        InfoPanelMode::OneColumn => crate::lang::tr!("tray.information.info_panel_one_column"),
        InfoPanelMode::TwoColumns => crate::lang::tr!("tray.information.info_panel_two_columns"),
        InfoPanelMode::ThreeColumns => {
            crate::lang::tr!("tray.information.info_panel_three_columns")
        }
        InfoPanelMode::FourColumns => crate::lang::tr!("tray.information.info_panel_four_columns"),
        InfoPanelMode::FiveColumns => crate::lang::tr!("tray.information.info_panel_five_columns"),
    }
}

/// What one `Info Panel -> Position` row is called, with `Best` marked as the default (see
/// `default_label` and `InfoPanelPosition`).
pub(super) fn info_panel_position_label(position: InfoPanelPosition) -> String {
    let label = match position {
        InfoPanelPosition::Best => {
            crate::lang::tr!("tray.information.info_panel_position_best")
        }
        InfoPanelPosition::Top => crate::lang::tr!("tray.information.info_panel_position_top"),
        InfoPanelPosition::Bottom => {
            crate::lang::tr!("tray.information.info_panel_position_bottom")
        }
        InfoPanelPosition::Left => crate::lang::tr!("tray.information.info_panel_position_left"),
        InfoPanelPosition::Right => {
            crate::lang::tr!("tray.information.info_panel_position_right")
        }
    };
    default_label(&label, position == DEFAULT_INFO_PANEL_POSITION)
}

/// The `Info Panel -> Position` choice a row index stands for (see
/// `ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE`).
pub(super) fn info_panel_position_at(index: u16) -> Option<InfoPanelPosition> {
    InfoPanelPosition::ALL.get(index as usize).copied()
}

/// The `Info Panel -> Columns` mode a row index stands for on one side, `horizontal` for the
/// top/bottom half and vertical for the left/right half (see
/// `ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE` and `ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE`).
pub(super) fn info_panel_mode_at(horizontal: bool, index: u16) -> Option<InfoPanelMode> {
    InfoPanelMode::offered(horizontal)
        .get(index as usize)
        .copied()
}

/// The `Information` submenu: `Verbosity` — whose `Hover Preview` and `Pin Mode` halves say how
/// much each preview's chrome says after the file's name — then a rule, then whether a hover
/// preview wears a chrome bar of its own (an opaque or translucent bar), an `Info Panel` beside
/// or around it, or nothing at all (the default). The chrome styles and the panel are one
/// choice: whichever row is picked, the rest are unchecked (see `HoverInfoMode`, `HoverChromeBar`
/// and `InfoPanelStyle`). The `Info Panel` submenu holds its `Persist in Pin Mode` switch at the
/// top, then `Position` (`Best`, `Top`, `Bottom`, `Left`, `Right`) above its `Columns`, whose
/// `Horizontal` half lists the panel arrangements (`Single Line`, `One Column` … `Five Columns`)
/// and whose `Vertical` half lists only the columns (`One Column` … `Five Columns`).
pub(super) fn append_information_menu(
    parent: HMENU,
    pin_info_mode: PinInfoMode,
    hover_info_mode: HoverInfoMode,
    chrome_bar: HoverChromeBar,
    info_panel: InfoPanelStyle,
    persist_in_pin_mode: bool,
) {
    let Some(info_guard) = MenuGuard::new() else {
        return;
    };
    let info = info_guard.handle();

    let Some(verbosity_guard) = MenuGuard::new() else {
        return;
    };
    let verbosity = verbosity_guard.handle();

    let Some(hover_guard) = MenuGuard::new() else {
        return;
    };
    let hover = hover_guard.handle();
    for (choice, id) in [
        (HoverInfoMode::Standard, ID_TRAY_HOVER_INFO_STANDARD),
        (HoverInfoMode::Verbose, ID_TRAY_HOVER_INFO_VERBOSE),
        (
            HoverInfoMode::ExtremelyDetailed,
            ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED,
        ),
    ] {
        append_labeled_item(hover, MF_STRING, id, &hover_info_mode_label(choice));
    }
    let _ = unsafe {
        CheckMenuRadioItem(
            hover,
            ID_TRAY_HOVER_INFO_STANDARD as u32,
            ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED as u32,
            match hover_info_mode {
                HoverInfoMode::Standard => ID_TRAY_HOVER_INFO_STANDARD as u32,
                HoverInfoMode::Verbose => ID_TRAY_HOVER_INFO_VERBOSE as u32,
                HoverInfoMode::ExtremelyDetailed => ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED as u32,
            },
            MF_BYCOMMAND.0,
        )
    };
    let _ = append_translated_submenu(
        verbosity,
        MF_STRING,
        hover_guard,
        &crate::lang::tr!("tray.information.hover_preview"),
    );

    let Some(pin_guard) = MenuGuard::new() else {
        return;
    };
    let pin = pin_guard.handle();
    append_pin_info_rows(pin, pin_info_mode);
    let _ = append_translated_submenu(
        verbosity,
        MF_STRING,
        pin_guard,
        &crate::lang::tr!("tray.pin_mode"),
    );

    let _ = append_translated_submenu(
        info,
        MF_STRING,
        verbosity_guard,
        &crate::lang::tr!("tray.information.verbosity"),
    );

    let _ = unsafe { AppendMenuW(info, MF_SEPARATOR, 0, PCWSTR::null()) };

    // The two bar rows above the info panel submenu and `None` below it. Their check marks are set
    // one by one (rather than with one `CheckMenuRadioItem` range) because the panel is a popup
    // row of its own between them and carries no command id of its own: a bar style marks its
    // own row, while the panel leaves all three unmarked and marks the panel row instead.
    for (choice, id) in [
        (HoverChromeBar::ChromeBar, ID_TRAY_HOVER_CHROME_BAR),
        (
            HoverChromeBar::ChromeBarTransparent,
            ID_TRAY_HOVER_CHROME_BAR_TRANSPARENT,
        ),
    ] {
        let flags = MF_STRING
            | if chrome_bar == choice {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            };
        append_labeled_item(info, flags, id, &hover_chrome_bar_label(choice));
    }

    let Some(panel_guard) = MenuGuard::new() else {
        return;
    };
    let panel = panel_guard.handle();

    append_labeled_item(
        panel,
        MF_STRING
            | if persist_in_pin_mode {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE,
        &crate::lang::tr!("tray.information.info_panel_persist_in_pin_mode"),
    );

    let Some(position_guard) = MenuGuard::new() else {
        return;
    };
    let position_menu = position_guard.handle();
    for (index, choice) in InfoPanelPosition::ALL.iter().copied().enumerate() {
        append_labeled_item(
            position_menu,
            MF_STRING,
            ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE + index as u16,
            &info_panel_position_label(choice),
        );
    }
    let active_position = InfoPanelPosition::ALL
        .iter()
        .position(|choice| *choice == info_panel.position)
        .unwrap_or(0) as u16;
    let _ = unsafe {
        CheckMenuRadioItem(
            position_menu,
            ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE as u32,
            (ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE + InfoPanelPosition::ALL.len() as u16 - 1)
                as u32,
            (ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE + active_position) as u32,
            MF_BYCOMMAND.0,
        )
    };
    let _ = append_translated_submenu(
        panel,
        MF_STRING,
        position_guard,
        &crate::lang::tr!("tray.information.info_panel_position"),
    );

    let Some(columns_guard) = MenuGuard::new() else {
        return;
    };
    let columns = columns_guard.handle();
    let horizontal_label = crate::lang::tr!("tray.information.info_panel_horizontal");
    let vertical_label = crate::lang::tr!("tray.information.info_panel_vertical");
    for (label, horizontal, active) in [
        (horizontal_label, true, info_panel.horizontal),
        (vertical_label, false, info_panel.vertical),
    ] {
        let Some(mode_guard) = MenuGuard::new() else {
            return;
        };
        let mode_menu = mode_guard.handle();
        let base = if horizontal {
            ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE
        } else {
            ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE
        };
        let offered = InfoPanelMode::offered(horizontal);
        for (index, choice) in offered.iter().copied().enumerate() {
            append_labeled_item(
                mode_menu,
                MF_STRING,
                base + index as u16,
                &info_panel_mode_label(choice),
            );
        }
        let active = if horizontal {
            active
        } else {
            active.for_vertical()
        };
        let active_mode = offered
            .iter()
            .position(|choice| *choice == active)
            .unwrap_or(0) as u16;
        let _ = unsafe {
            CheckMenuRadioItem(
                mode_menu,
                base as u32,
                (base + offered.len() as u16 - 1) as u32,
                (base + active_mode) as u32,
                MF_BYCOMMAND.0,
            )
        };
        let _ = append_translated_submenu(columns, MF_STRING, mode_guard, &label);
    }
    let _ = append_translated_submenu(
        panel,
        MF_STRING,
        columns_guard,
        &crate::lang::tr!("tray.information.info_panel_columns"),
    );
    let _ = append_translated_submenu(
        info,
        MF_STRING,
        panel_guard,
        &crate::lang::tr!("tray.information.info_panel"),
    );
    let panel_index = unsafe { GetMenuItemCount(info) - 1 };
    if panel_index >= 0 {
        let check = if chrome_bar == HoverChromeBar::InfoPanel {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };
        let _ = unsafe { CheckMenuItem(info, panel_index as u32, (MF_BYPOSITION | check).0) };
    }

    let none_flags = MF_STRING
        | if chrome_bar == HoverChromeBar::None {
            MF_CHECKED | MF_RADIOCHECK
        } else {
            MF_UNCHECKED
        };
    append_labeled_item(
        info,
        none_flags,
        ID_TRAY_HOVER_CHROME_BAR_NONE,
        &hover_chrome_bar_label(HoverChromeBar::None),
    );

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        info_guard,
        &crate::lang::tr!("tray.information"),
    );
}

/// What a `Shortcuts` mode row is called, with the answer the app starts at marked as the
/// default (see `default_label` and `PinShortcutsMode`).
pub(super) fn pin_shortcuts_mode_label(choice: PinShortcutsMode) -> String {
    let label = match choice {
        PinShortcutsMode::Global => crate::lang::tr!("tray.pin_shortcuts_global_mode"),
        PinShortcutsMode::ExplorerOnly => crate::lang::tr!("tray.pin_shortcuts_explorer_only"),
        PinShortcutsMode::InFocusOnly => crate::lang::tr!("tray.pin_shortcuts_in_focus_only"),
    };

    default_label(&label, choice == DEFAULT_PIN_SHORTCUTS_MODE)
}

pub(super) fn pin_shortcuts_global_mode_label() -> String {
    pin_shortcuts_mode_label(PinShortcutsMode::Global)
}

pub(super) fn pin_shortcuts_explorer_only_label() -> String {
    pin_shortcuts_mode_label(PinShortcutsMode::ExplorerOnly)
}

pub(super) fn pin_shortcuts_in_focus_only_label() -> String {
    pin_shortcuts_mode_label(PinShortcutsMode::InFocusOnly)
}

pub(super) fn pin_shortcuts_prioritize_label() -> String {
    crate::lang::tr!("tray.pin_shortcuts_prioritize")
}

/// The `Shortcuts` submenu: the switches of the pin mode shortcut's own behaviour, hung under
/// `Pin Mode` below `Always on Top` and above `Out of Focus`.
///
/// The three radio answers of the pin key's reach come first: `Global Mode`, in which pressing
/// the pin key again closes a standing pin (or brings a bubble back) from wherever the user
/// happens to be, `Explorer Only`, in which the same answer is given only while Explorer or
/// another supported listing is in the foreground, and `In-Focus Only` (the default), in which
/// the pin that holds the keyboard (or a focused bubble) is answered and the pin that follows an
/// item focused in a foreground listing's file view (`Update Preview → Follow Selection`) counts
/// as in focus, while the listing's chrome and an empty folder do not — in `Pin Mode Only` and
/// in `Both Mode` alike. A rule separates them from `Prioritize Shortcuts`, off, where a
/// Space the file has a shortcut for stays the file's; on, the pin key is the pin's own wherever
/// the two collide and those shortcuts are disabled. Last is `Affect Always On Top`, on where
/// the app starts and applying to all three modes: ticked, the mode also reaches a pin whose
/// `Always on Top` row is on; unticked, such a pin is answered only while it holds the keyboard —
/// the same immunity a detached window has.
pub(super) fn append_pin_shortcuts_menu(
    parent: HMENU,
    mode: PinShortcutsMode,
    affect_always_on_top: bool,
    prioritize: bool,
    pin_key: &str,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();
    let mode_flag = |candidate: PinShortcutsMode| {
        MF_STRING
            | if mode == candidate {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            }
    };
    append_labeled_item(
        menu,
        mode_flag(PinShortcutsMode::Global),
        ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE,
        &pin_shortcuts_global_mode_label(),
    );
    append_labeled_item(
        menu,
        mode_flag(PinShortcutsMode::ExplorerOnly),
        ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY,
        &pin_shortcuts_explorer_only_label(),
    );
    append_labeled_item(
        menu,
        mode_flag(PinShortcutsMode::InFocusOnly),
        ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY,
        &pin_shortcuts_in_focus_only_label(),
    );
    let _ = unsafe { AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null()) };
    append_labeled_item(
        menu,
        MF_STRING | if prioritize { MF_CHECKED } else { MF_UNCHECKED },
        ID_TRAY_PIN_SHORTCUTS_PRIORITIZE,
        &pin_shortcuts_prioritize_label(),
    );
    let affect_flags = MF_STRING
        | if affect_always_on_top {
            MF_CHECKED
        } else {
            MF_UNCHECKED
        };
    append_labeled_item(
        menu,
        affect_flags,
        ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP,
        &crate::lang::tr!("tray.affect_always_on_top"),
    );
    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &pin_shortcuts_menu_label(pin_key),
    );
}

/// What the two places a pinned window's minimize can put it are called, with the one the setting
/// starts at marked as the default (see `default_label` and `PinMinimizeTo`).
pub(super) fn pin_minimize_label(target: PinMinimizeTo) -> String {
    let label = match target {
        PinMinimizeTo::Bubble => crate::lang::tr!("tray.pin_minimize.bubble"),
        PinMinimizeTo::Taskbar => crate::lang::tr!("tray.pin_minimize.taskbar"),
    };

    default_label(&label, target == DEFAULT_PIN_MINIMIZE_TO)
}

pub(super) fn pin_scaling_label(mode: PinScalingMode) -> String {
    let label = match mode {
        PinScalingMode::UntilResized => crate::lang::tr!("tray.pin_scaling.until_resized"),
        PinScalingMode::UseScalingSettings => {
            crate::lang::tr!("tray.pin_scaling.use_scaling_settings")
        }
    };

    default_label(&label, mode == DEFAULT_PIN_SCALING_MODE)
}

/// What the two answers under `Pin Mode → Out of Focus` are called, with the one the setting
/// starts at marked as the default (see `default_label` and `PinOutOfFocus`).
pub(super) fn pin_out_of_focus_label(choice: PinOutOfFocus) -> String {
    let label = match choice {
        PinOutOfFocus::Nothing => crate::lang::tr!("tray.pin_out_of_focus.nothing"),
        PinOutOfFocus::Close => crate::lang::tr!("tray.pin_out_of_focus.close"),
    };

    default_label(&label, choice == DEFAULT_PIN_OUT_OF_FOCUS)
}

/// The row under each half of the `Volume` submenu's `Normalize`: whether a
/// level turned on a pinned window's own knob is the level the next preview is
/// played at — named for the level it keeps rather than for that it is
/// remembered.
pub(super) fn remember_volume_label() -> String {
    crate::lang::tr!("tray.remember_volume")
}

/// The row that offers the update a check found, which is the version it is of
/// and nothing else: the whole of what it says is what it offers.
pub(super) fn update_available_label(version: &str) -> String {
    // A portable run cannot be updated by the installer the release carries, so its row says what
    // the click does there: opens the page the new zip is on.
    if crate::paths::portable() {
        return crate::lang::trf!("tray.update_available_portable", version => version);
    }
    crate::lang::trf!("tray.update_available", version => version)
}

/// The `System` submenu's own label: the version the build is of, which is
/// where a user looks to see which one is running.
pub(super) fn system_menu_label(version: &str) -> String {
    crate::lang::trf!("tray.system", version => version)
}

/// The `Audio → Seek` submenu: where in a file a sound starts playing — the same
/// four ways the old `Volume → Audio Seek` offered, in the same order. Renamed because it
/// sits under `Audio` now rather than under `Volume` (see `audio_seek_label`).
pub(super) fn append_seek_menu_renamed(parent: HMENU, title: &str, seek: AudioSeek) {
    append_seek_menu(
        parent,
        title,
        ID_TRAY_AUDIO_SEEK_BASE,
        audio_seek_label,
        seek,
    );
}

/// The `Audio → Pin Mode → Seek` submenu: where in a file a *pinned* sound starts
/// playing — the same four ways the old `Volume → Pin Mode Audio Seek` offered, in the
/// same order. Renamed to plain `Seek` because it hangs under `Pin Mode`, beside `Shuffle`
/// and `End of File`, where the question is where a pinned file starts rather than which
/// sound is being played (see `pin_mode_audio_seek_label`).
pub(super) fn append_pin_seek_menu_renamed(parent: HMENU, title: &str, seek: AudioSeek) {
    append_seek_menu(
        parent,
        title,
        ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE,
        pin_mode_audio_seek_label,
        seek,
    );
}

/// One of the tray's two seek submenus: the four ways of starting a sound,
/// each listed under `title` as `label` words it and carrying the id `base`
/// hands out, the one `seek` names marked, and the submenu hung from
/// `parent`. The two submenus are the one question asked twice — once of the
/// hover's setting and once of the pin's — so they differ in nothing but
/// those three answers (see `append_seek_menu_renamed` and
/// `append_pin_seek_menu_renamed` for what each is).
fn append_seek_menu(
    parent: HMENU,
    title: &str,
    base: u16,
    label: fn(AudioSeek) -> String,
    seek: AudioSeek,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // The labels are kept for as long as the menu is being filled out, for the same reason the
    // `Avoid` labels are: `AppendMenuW` is handed a pointer, so the wide strings have to outlive
    // the call that lists them.
    let labels: Vec<Vec<u16>> = AUDIO_SEEK_CHOICES
        .iter()
        .map(|seek| {
            label(*seek)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, label) in labels.iter().enumerate() {
        let _ = unsafe {
            AppendMenuW(
                menu,
                MF_STRING,
                (base + index as u16) as usize,
                PCWSTR(label.as_ptr()),
            )
        };
    }

    // One of the ways is the setting, so one of them carries the radio mark; a way the menu does
    // not list is marked by nothing rather than by the wrong one.
    if let Some(index) = AUDIO_SEEK_CHOICES.iter().position(|way| *way == seek) {
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                base as u32,
                (base + AUDIO_SEEK_CHOICES.len() as u16 - 1) as u32,
                (base + index as u16) as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, title);
}

/// What a way of starting a sound is called in a menu: the words the tray
/// lists it under, with the way the setting that starts at `default` marked
/// as the default.
///
/// The three that are not a memory are worded as where the sound comes *from* rather than as
/// where it is — `From the Start` rather than `At Start` — because each one answers the question
/// the submenu's own name asks, which is where a hover drops the needle; `Remember` answers it
/// the fourth way, and is left as the one word a user already knows from every player they have
/// used.
fn seek_label(seek: AudioSeek, default: AudioSeek) -> String {
    let label = match seek {
        AudioSeek::Remember => crate::lang::tr!("tray.audio_seek.remember"),
        AudioSeek::Start => crate::lang::tr!("tray.audio_seek.start"),
        AudioSeek::Middle => crate::lang::tr!("tray.audio_seek.middle"),
        AudioSeek::Random => crate::lang::tr!("tray.audio_seek.random"),
    };

    default_label(&label, seek == default)
}

/// What a way of starting a sound is called in the menu: the words the tray lists it under, with
/// the way this setting starts at marked as the default.
pub(super) fn audio_seek_label(seek: AudioSeek) -> String {
    seek_label(seek, DEFAULT_AUDIO_SEEK)
}

/// What a way of starting a *pinned* sound is called in the menu:
/// the words the tray lists it under, with the way *this* setting
/// starts at marked as the default — which is not the way the
/// hover's setting starts, so the mark is the pin's own and not
/// the one `audio_seek_label` puts on the same words.
pub(super) fn pin_mode_audio_seek_label(seek: AudioSeek) -> String {
    seek_label(seek, DEFAULT_PIN_MODE_AUDIO_SEEK)
}

/// The `Video → Loop` / `Audio → Loop` row: the one row that says whether the
/// hovered film or sound goes round at the end of its file, carrying its check. It is a row of
/// the kind's own submenu rather than a submenu of its own — `Loop` is the one answer this app
/// offers for a hover's end — and it takes the id it is handed rather than a range (see
/// `ID_TRAY_VIDEO_LOOP`).
pub(super) fn append_loop_item(menu: HMENU, loop_id: u16, looping: bool, default: bool) {
    append_labeled_item(
        menu,
        MF_STRING | if looping { MF_CHECKED } else { MF_UNCHECKED },
        loop_id,
        &default_label(&crate::lang::tr!("tray.loop"), default),
    );
}

/// The `Pause on Minimize` row under each kind's own `Pin Mode` — one under `Video`,
/// one under `Audio`: whether a pin the minimize button put away holds the video or the sound it
/// is playing where it is, carrying its check. It moved here from the `Pin Mode → Minimize →
/// Pause` submenu, one row apiece, because what should go quiet while a pin is away is a
/// question about one kind of file — a film a user wants to go on hearing while a pin is away
/// is not a reason to let a podcast play on — so each kind's own `Pin Mode` answers it for
/// itself (see `toggle_pin_pause_audio`).
pub(super) fn append_pause_minimized_item(menu: HMENU, pause_id: u16, pause: bool) {
    append_labeled_item(
        menu,
        MF_STRING | if pause { MF_CHECKED } else { MF_UNCHECKED },
        pause_id,
        &crate::lang::tr!("tray.pause_on_minimize"),
    );
}

/// The `Audio → Pin Mode → Playlist` submenu: the rows a *pinned* sound's playlist band answers
/// — the list of the folder's sounds the card grows under itself (see `pin_playlist`). It hangs
/// under the sound's own `Pin Mode` rather than under a kind's rows because a band is only ever a
/// sound's card's, and it holds the two rows the band is a setting of: whether a sound taken up
/// pinned is given one (see `toggle_pin_playlist_always_open`), and whether the band's camera
/// follows the file the walk stepped onto (see `toggle_pin_camera_follows`).
pub(super) fn append_playlist_menu(
    parent: HMENU,
    always_open_id: u16,
    always_open: bool,
    follows_id: u16,
    follows: bool,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();
    append_labeled_item(
        menu,
        MF_STRING
            | if always_open {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        always_open_id,
        &default_label(
            &crate::lang::tr!("tray.playlist_always_open"),
            DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN,
        ),
    );
    append_labeled_item(
        menu,
        MF_STRING | if follows { MF_CHECKED } else { MF_UNCHECKED },
        follows_id,
        &default_label(
            &crate::lang::tr!("tray.camera_follows"),
            DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
        ),
    );
    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.playlist"),
    );
}

/// The `Video → Pin Mode → Shuffle`, `Audio → Pin Mode → Shuffle` and
/// `Image → Pin Mode → Shuffle` rows:
/// whether the next file a *pinned* preview steps on to — the end of a file its `End of
/// File` row calls `Jump`, a caption's next press, a forward key — is a random file of the
/// same kind rather than the one beside it, carrying its check. A hover has no next file,
/// so the row is the pin's own, and a step back is the file before it either way (see
/// `toggle_pin_shuffle`).
pub(super) fn append_shuffle_item(menu: HMENU, shuffle_id: u16, shuffle: bool, default: bool) {
    append_labeled_item(
        menu,
        MF_STRING | if shuffle { MF_CHECKED } else { MF_UNCHECKED },
        shuffle_id,
        &default_label(&crate::lang::tr!("tray.shuffle"), default),
    );
}

/// The `Image -> Apply Metadata` submenu: one switch per metadata family.
///
/// A family is read, listed on the details card and applied to the picture only while its
/// row is checked; EXIF is the one that ships checked, because orientation lives there and
/// a picture stored sideways is otherwise drawn sideways (see `formats::metadata`). The
/// rows are the same six whatever the file is: what a file holds is the card's answer, and
/// a row that came and went with the hovered file's metadata would be a menu that changes
/// shape under the hand.
pub(super) fn append_metadata_menu(parent: HMENU, settings: crate::formats::metadata::Settings) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();
    let defaults = crate::formats::metadata::Settings::default();
    for (id, label, value, default) in [
        (ID_TRAY_METADATA_EXIF, "EXIF", settings.exif, defaults.exif),
        (ID_TRAY_METADATA_IPTC, "IPTC", settings.iptc, defaults.iptc),
        (ID_TRAY_METADATA_XMP, "XMP", settings.xmp, defaults.xmp),
        (ID_TRAY_METADATA_C2PA, "C2PA", settings.c2pa, defaults.c2pa),
        (
            ID_TRAY_METADATA_MAKER_NOTES,
            "MakerNotes",
            settings.maker_notes,
            defaults.maker_notes,
        ),
    ] {
        append_labeled_item(
            menu,
            MF_STRING | if value { MF_CHECKED } else { MF_UNCHECKED },
            id,
            &default_label(label, default),
        );
    }
    // `ICC Color Profile` is the one family whose row is words rather than a proper name, so it
    // is the one looked up in the language files.
    append_labeled_item(
        menu,
        MF_STRING
            | if settings.icc {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_TRAY_METADATA_ICC,
        &default_label(&crate::lang::tr!("tray.metadata.icc"), defaults.icc),
    );
    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.metadata_menu"),
    );
}

/// The `Video → Pin Mode → End of File` / `Audio → Pin Mode → End of File`
/// submenu: the three things a pinned film or sound can do at the end of its file, with the
/// one in force carrying its mark.
///
/// The three are one radio group rather than a switch over a list: exactly one of them is in
/// force, and they are the three answers there are — the file left where it ended (`Pause`),
/// the same file again (`Loop`), and the walk's next one (`Jump`, which the kind's own
/// `Shuffle` row decides between the file beside it and a random one of the same kind). One
/// builder serves both kinds because the two are the same question asked twice — once of the
/// film's end and once of the sound's — and each range is what says which setting the click
/// was meant for.
pub(super) fn append_end_of_file_menu(
    parent: HMENU,
    base: u16,
    end_of_file: PinEndOfFile,
    default: PinEndOfFile,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    let labels: Vec<Vec<u16>> = PIN_END_OF_FILE_CHOICES
        .iter()
        .map(|choice| {
            end_of_file_label(*choice, default)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();
    for (index, label) in labels.iter().enumerate() {
        let _ = unsafe {
            AppendMenuW(
                menu,
                MF_STRING,
                (base + index as u16) as usize,
                PCWSTR(label.as_ptr()),
            )
        };
    }
    if let Some(index) = PIN_END_OF_FILE_CHOICES
        .iter()
        .position(|choice| *choice == end_of_file)
    {
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                base as u32,
                (base + PIN_END_OF_FILE_CHOICES.len() as u16 - 1) as u32,
                (base + index as u16) as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.end_of_file"),
    );
}

/// The `Video → Pin Mode` / `Audio → Pin Mode` submenu: the rows that are a
/// *pinned* preview's own — whether it holds what it is playing while it is minimized,
/// whether its forward steps shuffle, and what its end of file does — with the sound's own
/// seek row hung under it last. One builder serves both kinds because the two ask the same
/// questions of a film and of a sound (see `append_pause_minimized_item`,
/// `append_shuffle_item`, `append_end_of_file_menu` and `append_pin_seek_menu_renamed`).
///
/// The menu is handed back because the sound hangs one more row inside it: the caller that
/// asked for the submenu is the one that knows whether there is a seek to put in it.
#[allow(clippy::too_many_arguments)] // Each one is a row of the submenu, and a struct of them would be a type for one call.
pub(super) fn append_pin_mode_menu(
    parent: HMENU,
    pause_id: u16,
    pause: bool,
    shuffle_id: u16,
    shuffle: bool,
    shuffle_default: bool,
    end_of_file_base: u16,
    end_of_file: PinEndOfFile,
    end_of_file_default: PinEndOfFile,
) -> Option<HMENU> {
    let menu_guard = MenuGuard::new()?;
    let menu = menu_guard.handle();
    append_pause_minimized_item(menu, pause_id, pause);
    append_shuffle_item(menu, shuffle_id, shuffle, shuffle_default);
    append_end_of_file_menu(menu, end_of_file_base, end_of_file, end_of_file_default);
    append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.pin_mode"),
    )
    .then_some(menu)
}

/// What an end of file is called in the menu: the words the tray lists it under, with the way
/// the setting starts at marked as the default.
pub(super) fn end_of_file_label(end_of_file: PinEndOfFile, default: PinEndOfFile) -> String {
    let label = match end_of_file {
        PinEndOfFile::Pause => crate::lang::tr!("tray.end_of_file.pause"),
        PinEndOfFile::Loop => crate::lang::tr!("tray.end_of_file.loop"),
        PinEndOfFile::Continue => crate::lang::tr!("tray.end_of_file.continue"),
    };

    default_label(&label, end_of_file == default)
}

/// The end of file an item of an `End of File` submenu stands for, by the position it was
/// listed at. An id past the last choice the menu offered is one that is not there.
pub(super) fn end_of_file_at(index: u16) -> Option<PinEndOfFile> {
    PIN_END_OF_FILE_CHOICES.get(index as usize).copied()
}

/// The `Explorer Poll` submenu — the loop's own tick: how often the
/// app looks at the pointer's world while Explorer has focus, with the
/// tick it is at marked.
pub(super) fn append_tick_menu(parent: HMENU, title: &str, base: u16, tick_ms: u64) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // The labels are kept for as long as the menu is being filled out, for the same
    // reason the `Avoid` labels are: `AppendMenuW` is handed a pointer, so the wide
    // strings have to outlive the call that lists them.
    let labels: Vec<Vec<u16>> = TICK_CHOICES_MS
        .iter()
        .map(|tick| {
            tick_label(*tick)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, label) in labels.iter().enumerate() {
        let _ = unsafe {
            AppendMenuW(
                menu,
                MF_STRING,
                (base + index as u16) as usize,
                PCWSTR(label.as_ptr()),
            )
        };
    }

    // One of the rates is the setting, so one of them carries the radio mark; a tick the
    // menu does not list is marked by nothing rather than by the nearest one.
    if let Some(index) = TICK_CHOICES_MS.iter().position(|tick| *tick == tick_ms) {
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                base as u32,
                (base + TICK_CHOICES_MS.len() as u16 - 1) as u32,
                (base + index as u16) as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, title);
}

/// What a tick is called in the menu: the wait it stands for, in milliseconds, with the
/// one the app starts at marked as the default.
fn tick_label(tick_ms: u64) -> String {
    default_label(
        &crate::lang::trf!("tray.ms", value => tick_ms.to_string()),
        tick_ms == DEFAULT_TICK_MS,
    )
}

/// One half of the `Background` submenu: the backdrops a preview can be drawn over,
/// with the one that half is on marked and the one it starts at marked as the default.
/// The halves list the same choices, which is why one builder is handed the base of the
/// ids, the choices and the backdrop to mark rather than the items themselves — the
/// texture's half excepted, which lists two of the four (see `DDS_BACKGROUND_CHOICES`).
pub(super) fn append_background_menu(
    parent: HMENU,
    title: &str,
    base: u16,
    choices: &[TransparentBackground],
    background: TransparentBackground,
    default: TransparentBackground,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // The labels are kept for as long as the menu is being filled out, for the same
    // reason the cache labels are: `AppendMenuW` is handed a pointer, so the wide
    // strings have to outlive the call that lists them.
    let labels: Vec<Vec<u16>> = choices
        .iter()
        .map(|choice| {
            background_label(*choice, default)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, choice) in choices.iter().enumerate() {
        let flags = MF_STRING
            | if *choice == background {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            };
        let _ = unsafe {
            AppendMenuW(
                menu,
                flags,
                (base + index as u16) as usize,
                PCWSTR(labels[index].as_ptr()),
            )
        };
    }

    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, title);
}

/// What a backdrop is called in the menu: the spelling `config.ini` uses, capitalized, with
/// the one the setting starts at marked as the default. Which of the four a setting starts
/// at is the setting's own — a picture's is the squares, a specimen's is white — which is why
/// the one to mark is handed in rather than written into the words.
pub(super) fn background_label(
    background: TransparentBackground,
    default: TransparentBackground,
) -> String {
    let label = match background {
        TransparentBackground::Transparent => crate::lang::tr!("tray.background.transparent"),
        TransparentBackground::Black => crate::lang::tr!("tray.background.black"),
        TransparentBackground::White => crate::lang::tr!("tray.background.white"),
        TransparentBackground::Checkerboard => crate::lang::tr!("tray.background.checkerboard"),
    };

    default_label(&label, background == default)
}

/// The backdrop an item of the `Background` submenu stands for, by the position it
/// was listed at. An id past the last choice the menu offered is one that is not
/// there.
pub(super) fn background_at(index: u16) -> Option<TransparentBackground> {
    BACKGROUND_CHOICES.get(index as usize).copied()
}

/// And the same for an item of the texture's half, which is the one half that offers two
/// backdrops of the four rather than all of them.
pub(super) fn dds_background_at(index: u16) -> Option<TransparentBackground> {
    DDS_BACKGROUND_CHOICES.get(index as usize).copied()
}

/// And the same for an item of a page's half, which is the one half that offers three
/// backdrops of the four — everything but the transparency a page is not drawn over.
pub(super) fn html_background_at(index: u16) -> Option<TransparentBackground> {
    HTML_BACKGROUND_CHOICES.get(index as usize).copied()
}

/// And the same for an item of the zoom's half, which offers the three backdrops that fill
/// a band beside a picture and leaves the one that would not: the band is filled by the
/// window rather than looked through, since the window is layered and hit-tested by the
/// shape of its pixels (see `ZOOM_BACKGROUND_CHOICES`).
pub(super) fn zoom_background_at(index: u16) -> Option<TransparentBackground> {
    ZOOM_BACKGROUND_CHOICES.get(index as usize).copied()
}

/// One of the display-share submenus — `Vector`, `Text`, `Ebook`,
/// `Document`, `Font` and `Design`: the shares of the display a
/// document is drawn at, with the one the setting is on marked, and
/// nothing marked for a share the menu does not offer — which is what
/// a hand-edited `config.ini` can ask for. `default` says which of the
/// shares this setting starts at, so the one it names is the one the
/// label marks.
///
/// Each opens with the `By Screen` row between separators, because
/// the first thing a reader of the submenu is told is what the
/// shares below are of.
pub(super) fn append_document_scale_menu(
    parent: HMENU,
    title: &str,
    base: u16,
    scale: PreviewScale,
    default: PreviewScale,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    append_by_screen_info_row(menu);

    // The labels are kept for as long as the menu is being filled out, for the same
    // reason the cache labels are: `AppendMenuW` is handed a pointer, so the wide
    // strings have to outlive the call that lists them.
    let labels: Vec<Vec<u16>> = DOCUMENT_SCALE_CHOICES
        .iter()
        .map(|choice| {
            document_scale_label(*choice, default)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, choice) in DOCUMENT_SCALE_CHOICES.iter().enumerate() {
        let flags = MF_STRING
            | if *choice == scale {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            };
        let _ = unsafe {
            AppendMenuW(
                menu,
                flags,
                (base + index as u16) as usize,
                PCWSTR(labels[index].as_ptr()),
            )
        };
    }

    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, title);
}

/// The `By Screen` row a display-share submenu opens with, with a separator
/// above it and another under it: what the shares below are of, rather than a
/// share itself. The row names a group rather than offering anything, so it is
/// greyed and given no id at all — a click on it lands on command 0, which the
/// window proc ignores (see `append_codecs_menu` for the same id-less treatment
/// the other way round, where an inert row is left normal-looking).
fn append_by_screen_info_row(menu: HMENU) {
    let _ = unsafe { AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null()) };

    append_labeled_item(
        menu,
        MF_STRING | MF_GRAYED,
        0,
        &crate::lang::tr!("tray.by_screen"),
    );

    let _ = unsafe { AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null()) };
}

/// The `By Own Size` row a bitmap's submenu puts its own-size shares
/// under, with a separator above it and another below: the shares
/// that follow are of a bitmap's own size rather than of the display,
/// and the row names the basis the same way `By Screen` names the one
/// above. It is greyed and carries no command either, for the same
/// reason (see `append_by_screen_info_row`).
fn append_by_own_size_info_row(menu: HMENU) {
    let _ = unsafe { AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null()) };

    append_labeled_item(
        menu,
        MF_STRING | MF_GRAYED,
        0,
        &crate::lang::tr!("tray.by_own_size"),
    );

    let _ = unsafe { AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null()) };
}

/// The `Image`, `Video` and `Animated` submenus: the shares a
/// bitmap — a picture, a video's first frame and the player window
/// over it, or a frame that moves — is drawn at, with the one the
/// setting is on marked and nothing marked for a share the menu does
/// not offer, which is what a hand-edited `config.ini` can ask for.
/// One builder serves all three because the three are the same
/// question asked of three kinds of file: the shares are one list,
/// the labels are one function, and what differs is only which
/// setting the submenu writes and the id its items carry.
///
/// The shares are of two bases, and the submenu says which is which
/// around the items themselves: the shares of the display's fitted
/// size open it, under a `By Screen` row, and the shares of a
/// bitmap's own size close it, under a `By Own Size` row, each row
/// bracketed by separators.
pub(super) fn append_bitmap_scale_menu(
    parent: HMENU,
    title: &str,
    base: u16,
    scale: PreviewScale,
    default: PreviewScale,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    append_by_screen_info_row(menu);

    // Where the own-size group begins: the first share of a size of
    // the file's own, which is the boundary the `By Own Size` row and
    // the separators around it stand at.
    let own_size_begin = BITMAP_SCALE_CHOICES
        .iter()
        .position(|choice| matches!(choice, PreviewScale::Percent(_)))
        .unwrap_or(BITMAP_SCALE_CHOICES.len());

    // The labels are kept for as long as the menu is being filled out, for the same
    // reason the cache labels are: `AppendMenuW` is handed a pointer, so the wide
    // strings have to outlive the call that lists them.
    let labels: Vec<Vec<u16>> = BITMAP_SCALE_CHOICES
        .iter()
        .map(|choice| {
            bitmap_scale_label(*choice, default)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, label) in labels.iter().enumerate() {
        if index == own_size_begin {
            append_by_own_size_info_row(menu);
        }

        let _ = unsafe {
            AppendMenuW(
                menu,
                MF_STRING,
                (base + index as u16) as usize,
                PCWSTR(label.as_ptr()),
            )
        };
    }

    // One of the shares is the setting, so one of them carries the radio mark; a
    // share the menu does not list is marked by nothing rather than by the wrong
    // one. The mark is over the ids the items carry, which are one run of the
    // base however the two groups and their rows are interleaved.
    if let Some(index) = BITMAP_SCALE_CHOICES
        .iter()
        .position(|choice| *choice == scale)
    {
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                base as u32,
                (base + BITMAP_SCALE_CHOICES.len() as u16 - 1) as u32,
                (base + index as u16) as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, title);
}

/// The `Audio` submenu under `Scaling`: the shares of the display a sound's card is
/// laid out over, with the one the setting is on marked, and nothing marked
/// for a share the menu does not offer — which is what a hand-edited
/// `config.ini` can ask for. The shares are of the display rather than of a
/// size of the file's own, because a card holds nothing of the sound to take
/// a share of — what it holds is laid out over the room it is given — so the
/// labels are the document scale's, which name the same question, and the
/// submenu opens with the `By Screen` row, between separators, like those do.
pub(super) fn append_audio_scale_menu(
    parent: HMENU,
    title: &str,
    base: u16,
    scale: PreviewScale,
    default: PreviewScale,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    append_by_screen_info_row(menu);

    // The labels are kept for as long as the menu is being filled out, for the same
    // reason the cache labels are: `AppendMenuW` is handed a pointer, so the wide
    // strings have to outlive the call that lists them.
    let labels: Vec<Vec<u16>> = AUDIO_SCALE_CHOICES
        .iter()
        .map(|choice| {
            document_scale_label(*choice, default)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, choice) in AUDIO_SCALE_CHOICES.iter().enumerate() {
        let flags = MF_STRING
            | if *choice == scale {
                MF_CHECKED | MF_RADIOCHECK
            } else {
                MF_UNCHECKED
            };
        let _ = unsafe {
            AppendMenuW(
                menu,
                flags,
                (base + index as u16) as usize,
                PCWSTR(labels[index].as_ptr()),
            )
        };
    }

    let _ = append_translated_submenu(parent, MF_STRING, menu_guard, title);
}

/// What a share a bitmap is drawn at is called in the menu: the
/// percentage itself, with the one the setting starts at marked as
/// the default. Both bases name a share by the same number — the
/// `By Screen` and `By Own Size` rows say which basis it is of — and
/// taking the whole of either is not a percentage, so it is named
/// for what it does.
pub(super) fn bitmap_scale_label(scale: PreviewScale, default: PreviewScale) -> String {
    let label = match scale {
        PreviewScale::FitToScreenReduced(percent) | PreviewScale::Percent(percent) => {
            crate::lang::trf!("tray.percent", value => percent.to_string())
        }
        _ => crate::lang::tr!("tray.scale.fit"),
    };

    default_label(&label, scale == default)
}

/// What a share of the display is called in the menu: the percentage itself, with the
/// one the setting starts at marked as the default. The whole room is not a percentage
/// of it, so it is named for what it is.
pub(super) fn document_scale_label(scale: PreviewScale, default: PreviewScale) -> String {
    let label = match scale {
        PreviewScale::Percent(percent) => {
            crate::lang::trf!("tray.percent", value => percent.to_string())
        }
        _ => crate::lang::tr!("tray.scale.fit"),
    };

    default_label(&label, scale == default)
}

/// The share of the display an item of a `… Scaling` submenu stands for, by the
/// position it was listed at. An id past the last choice the menu offered is one that
/// is not there.
pub(super) fn document_scale_at(index: u16) -> Option<PreviewScale> {
    DOCUMENT_SCALE_CHOICES.get(index as usize).copied()
}

/// The share of the display an item of the `Audio` submenu stands
/// for, by the position it was listed at — the share a sound's card is laid
/// out over. An id past the last choice the menu offered is one that is not
/// there.
pub(super) fn audio_scale_at(index: u16) -> Option<PreviewScale> {
    AUDIO_SCALE_CHOICES.get(index as usize).copied()
}

/// The `Engine → Video Engine` submenu: the `Fallback` switch at the
/// top, then the engines it decides between. An engine this machine
/// does not have is greyed, since there is nothing there to choose;
/// `Best` is the default and carries the mark.
pub(super) fn append_video_engine_menu(parent: HMENU, snap: &AppConfig) {
    let selected = snap.video_engine;
    let fallback = snap.video_engine_fallback;

    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    append_labeled_item(
        menu,
        MF_STRING | if fallback { MF_CHECKED } else { MF_UNCHECKED },
        ID_TRAY_VIDEO_ENGINE_FALLBACK,
        &crate::lang::tr!("tray.fallback"),
    );
    let _ = unsafe { AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null()) };

    for (index, engine) in VIDEO_ENGINE_CHOICES.iter().enumerate() {
        match engine {
            // MPV and FFmpeg are popups, like the Office engines with a program of their
            // own: each is one player among however many this machine has, plus one picked
            // in a file dialog, and that choice is made under its name (see
            // `append_video_path_menu`). Their parent rows are plain — a bullet cannot
            // cross from a submenu to its parent — and never greyed, because the picker
            // that could give them a program stays reachable where detection found none.
            VideoEngine::Mpv | VideoEngine::Ffmpeg => {
                append_video_path_menu(menu, snap, *engine);
            }
            _ => {
                // A flat row is greyed for an engine this machine has not got: `Best` and
                // `Native` are always here, and `Hybrid` needs `ffplay` (see
                // `VideoEngine::installed_in`).
                let unavailable = !engine.installed_in(snap);

                append_labeled_item(
                    menu,
                    MF_STRING | if unavailable { MF_GRAYED } else { MF_ENABLED },
                    ID_TRAY_VIDEO_ENGINE_BASE + index as u16,
                    &video_engine_label(*engine),
                );
            }
        }
    }

    // The bullet at this level, where the engine in force is a flat row: a popup engine's
    // bullet sits on its active path row instead, and the flat rows carry none (see
    // `append_office_engine_menu`, which puts the same mark the same way). Each flat row
    // is marked on its own, there being no contiguous range of them to mark at once.
    for (index, engine) in VIDEO_ENGINE_CHOICES.iter().enumerate() {
        if matches!(engine, VideoEngine::Mpv | VideoEngine::Ffmpeg) {
            continue;
        }
        let id = ID_TRAY_VIDEO_ENGINE_BASE + index as u16;
        if selected == *engine {
            let _ = unsafe {
                CheckMenuRadioItem(menu, id as u32, id as u32, id as u32, MF_BYCOMMAND.0)
            };
        } else {
            let _ = unsafe { CheckMenuItem(menu, id as u32, (MF_BYCOMMAND | MF_UNCHECKED).0) };
        }
    }

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.video_engine"),
    );
}

/// What an engine row is called: the engine's name, with the one the app starts at marked.
pub(super) fn video_engine_label(engine: VideoEngine) -> String {
    let label = match engine {
        VideoEngine::Best => crate::lang::tr!("tray.video_engine.best"),
        VideoEngine::Mpv => "MPV".to_string(),
        VideoEngine::Native => crate::lang::tr!("tray.video_engine.native"),
        VideoEngine::Ffmpeg => "FFmpeg".to_string(),
        VideoEngine::Hybrid => crate::lang::tr!("tray.video_engine.hybrid"),
    };
    default_label(&label, engine == DEFAULT_VIDEO_ENGINE)
}

/// One video engine with programs of its own: the engine itself, and under it where its
/// program comes from — every installation detected on this machine, and the one the user
/// points at.
///
/// MPV is one program, so its rows are `mpv.exe` paths. FFmpeg is three programs in one
/// folder, so its rows are folders written as the `ffplay.exe` that stands for each one;
/// its picker takes any of the three as the pointer and keeps the folder's `ffplay.exe`
/// (see `codecs::ffmpeg_installation_of`).
///
/// The parent row is plain, for the reason the Office popup engines' are: the bullet for
/// the engine in force sits on its active path row below, and only there. Picking either a
/// detected row or the picker also makes this engine the one films are asked of, the way
/// picking an Office path row makes that engine the one documents are asked of.
fn append_video_path_menu(parent: HMENU, snap: &AppConfig, engine: VideoEngine) {
    let installs = match engine {
        VideoEngine::Mpv => codecs::mpv_installs(),
        VideoEngine::Ffmpeg => codecs::ffmpeg_installs(),
        _ => return,
    };
    let base = match engine {
        VideoEngine::Mpv => ID_TRAY_MPV_BASE,
        _ => ID_TRAY_FFMPEG_PATH_BASE,
    };
    let chosen_text = match engine {
        VideoEngine::Mpv => snap.mpv_path.trim(),
        _ => snap.ffmpeg_path.trim(),
    };
    let chosen = (!chosen_text.is_empty()).then(|| Path::new(chosen_text));
    let in_use = match engine {
        VideoEngine::Mpv => codecs::resolve_mpv(chosen, &installs),
        _ => codecs::resolve_ffmpeg(chosen, &installs),
    };

    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    let items = video_path_items(&installs, chosen_text, in_use.as_deref());

    // With nothing detected the first row says so, greyed, and the picker follows it: the
    // two rows are the `Not detected` row and the picker the Office engines have, with the
    // picker never greyed — pointing at a program that is there is what gives an
    // undetected engine a program to run.
    let not_detected = crate::lang::tr!("tray.not_detected");
    let mut rows: Vec<(u16, &str, MENU_ITEM_FLAGS)> = Vec::new();
    if installs.is_empty() {
        rows.push((base, &not_detected, MF_STRING | MF_GRAYED));
    }
    for (index, (label, _)) in items.iter().enumerate() {
        let offset = video_path_row_offset(installs.len(), index);
        rows.push((base + offset as u16, label, MF_STRING));
    }
    for (id, label, flags) in &rows {
        append_labeled_item(menu, *flags, *id, label);
    }

    // The only bullet in this engine's submenu, and only when it is the engine in force:
    // on the row naming the program in use — its detected installation, or the picked one
    // where detection does not know it.
    if snap.video_engine == engine {
        if let Some(index) = items.iter().position(|(_, marked)| *marked) {
            let id = base + video_path_row_offset(installs.len(), index) as u16;
            let last = base + video_path_row_offset(installs.len(), items.len() - 1) as u16;
            let _ = unsafe {
                CheckMenuRadioItem(menu, base as u32, last as u32, id as u32, MF_BYCOMMAND.0)
            };
        }
    }

    let label: Vec<u16> = video_engine_label(engine)
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();

    let _ = menu_guard.append_to(parent, MF_STRING, PCWSTR(label.as_ptr()));
}

/// The command offset of a path submenu's `index`-th item, where the submenu has
/// `installs` detected rows: past a `Not detected` row where there is nothing detected,
/// at the item's own position otherwise. The picker is the last item either way, and a
/// click is resolved against this same offset (see `event_loop`).
pub(super) fn video_path_row_offset(installs: usize, index: usize) -> usize {
    index + usize::from(installs == 0)
}

/// What a video engine's path submenu lists: one item per detected installation, in the
/// order they were found, and the picker last — `(…)` until a program outside detection is
/// pointed at, and that path after, shortened from the front like the Office engines'.
///
/// The second value of each item is whether it is the one in use: a detected row where the
/// resolution lands on an installation, the picker where it lands on a path detection does
/// not know — which is how a picked install (a value detection also finds) still marks its
/// detected row rather than the picker. With no installations the picker is the only item.
pub(super) fn video_path_items(
    installs: &[PathBuf],
    chosen: &str,
    in_use: Option<&Path>,
) -> Vec<(String, bool)> {
    let chosen = chosen.trim();
    let chosen_path = (!chosen.is_empty()).then(|| Path::new(chosen));
    let picked_outside = chosen_path
        .is_some_and(|picked| !installs.iter().any(|install| install.as_path() == picked));

    let mut items: Vec<(String, bool)> = installs
        .iter()
        .map(|install| {
            (
                path_row_label(install, OFFICE_LABEL_BUDGET),
                Some(install.as_path()) == in_use,
            )
        })
        .collect();

    let custom_label = if picked_outside {
        path_row_label(chosen_path.unwrap(), OFFICE_LABEL_BUDGET)
    } else {
        "(\u{2026})".to_string()
    };
    let custom_in_use = in_use.is_some()
        && !installs
            .iter()
            .any(|install| Some(install.as_path()) == in_use);
    items.push((custom_label, custom_in_use));

    items
}

/// The `Engine → Office Engine` submenu: which engine an Office document's page is asked of,
/// with the setting's own choice marked.
///
/// Every engine is listed, whether this machine has it or not. Microsoft Office is a flat
/// row: it is reached through its own registration, so there is no program to point at.
/// LibreOffice and ONLYOFFICE are popups instead, because each has a choice of its own
/// under it: which program it runs, the one found on this machine or one the user points
/// at. ArtCraft is a popup of its own below them (`append_artcraft_menu`), whose `Enabled`
/// row carries its bullet inside the submenu. A Windows radio bullet cannot cross from a
/// submenu to its parent row, so a popup engine carries no bullet of its own: when one is
/// the engine, the bullet is on neither flat row and the single bullet sits on its active
/// path row below, and an engine that is not in force has no bullet on either of its path
/// rows at all (see `append_office_path_menu`).
pub(super) fn append_office_engine_menu(parent: HMENU, snap: &AppConfig) {
    let selected = snap.office_engine;

    let Some(office_menu_guard) = MenuGuard::new() else {
        return;
    };
    let office_menu = office_menu_guard.handle();

    let microsoft_office = default_label(
        OfficeEngine::MicrosoftOffice.label(),
        DEFAULT_OFFICE_ENGINE == OfficeEngine::MicrosoftOffice,
    );
    // Greyed where none of the three applications is registered: a flat row with no program
    // to point at has nowhere else to go, and there is nothing there to choose. The popup
    // engines below are greyed row by row instead (see `append_office_path_menu`), so the
    // picker that could still give one a program stays reachable.
    append_labeled_item(
        office_menu,
        MF_STRING
            | if OfficeEngine::MicrosoftOffice.installed_in(snap) {
                MF_ENABLED
            } else {
                MF_GRAYED
            },
        ID_TRAY_ENGINE_OFFICE_MS,
        &microsoft_office,
    );

    for engine in OFFICE_PATH_ENGINES {
        append_office_path_menu(office_menu, snap, engine);
    }

    append_artcraft_menu(office_menu, snap);

    if selected == OfficeEngine::MicrosoftOffice {
        let _ = unsafe {
            CheckMenuRadioItem(
                office_menu,
                ID_TRAY_ENGINE_OFFICE_MS as u32,
                ID_TRAY_ENGINE_OFFICE_MS as u32,
                ID_TRAY_ENGINE_OFFICE_MS as u32,
                MF_BYCOMMAND.0,
            )
        };
    } else {
        // A popup engine is the engine: no bullet at this level, because the one bullet
        // sits on its active path row (see `append_office_path_menu`).
        let _ = unsafe {
            CheckMenuItem(
                office_menu,
                ID_TRAY_ENGINE_OFFICE_MS as u32,
                (MF_BYCOMMAND | MF_UNCHECKED).0,
            )
        };
    }

    // What is asked when the engine above cannot read the document at all: a choice of its
    // own, below the engines rather than among them.
    let _ = unsafe { AppendMenuW(office_menu, MF_SEPARATOR, 0, PCWSTR::null()) };
    append_office_fallback_menu(office_menu, snap);

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        office_menu_guard,
        &crate::lang::tr!("tray.office_engine"),
    );
}

/// The `Fallback` submenu: which engine is asked when the chosen one cannot read a document.
///
/// It is the only row of the Office Engine submenu that is not an engine in its own right, and
/// it is listed below a separator for that reason. `Best` is the app's own walk of the engines
/// this machine has; a named one is that engine alone (see `office_formats::engine_chain`).
fn append_office_fallback_menu(parent: HMENU, snap: &AppConfig) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    for (index, fallback) in OFFICE_FALLBACK_CHOICES.iter().enumerate() {
        // A named fallback naming an engine that is not here is greyed, there being nothing
        // there to fall back to; `Best` is the walk of what is here and is never greyed
        // (see `append_video_engine_menu`, which greys its rows the same way).
        let unavailable = fallback
            .engine()
            .is_some_and(|engine| !engine.installed_in(snap));
        append_labeled_item(
            menu,
            MF_STRING | if unavailable { MF_GRAYED } else { MF_ENABLED },
            ID_TRAY_OFFICE_FALLBACK_BASE + index as u16,
            &office_fallback_label(*fallback),
        );
    }

    if let Some(index) = OFFICE_FALLBACK_CHOICES
        .iter()
        .position(|choice| *choice == snap.office_fallback)
    {
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                ID_TRAY_OFFICE_FALLBACK_BASE as u32,
                (ID_TRAY_OFFICE_FALLBACK_BASE + OFFICE_FALLBACK_CHOICES.len() as u16 - 1) as u32,
                (ID_TRAY_OFFICE_FALLBACK_BASE + index as u16) as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.fallback"),
    );
}

/// What a fallback choice is called in the menu: `Best` is words and so looks them up, while a
/// named engine is its own name in every language.
fn office_fallback_label(fallback: OfficeFallback) -> String {
    match fallback {
        OfficeFallback::Best => crate::lang::tr!("tray.best"),
        other => other.label().to_string(),
    }
}

/// One Office engine with a program of its own: the engine itself, and under it where that
/// program comes from — LibreOffice's `soffice.exe` and ONLYOFFICE's alike.
///
/// The parent row is plain — no bullet, no glyph in its label — because a bullet cannot cross
/// from these rows to it. The bullet is here instead, and only where this engine is the one
/// in force: on the row naming the program it runs, the detected one or the pointed-at one.
/// An engine that is not in force has no bullet on either row, whatever path it would use
/// were it picked. Each row is written as the path it is, shortened from the front the way
/// the `MPV` row's installs are. The detected row is greyed where nothing was detected —
/// there is no detected program to choose — and the picker row is always enabled: a machine
/// that has never had the engine in the folders detection searches can still be pointed at
/// one, and picking a program that is there is what gives the engine a program to run.
/// Picking either row also makes this engine the one Office documents are asked of.
fn append_office_path_menu(parent: HMENU, snap: &AppConfig, engine: OfficeEngine) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    let Some(position) = OFFICE_PATH_ENGINES
        .iter()
        .position(|listed| *listed == engine)
    else {
        return;
    };
    let base = ID_TRAY_OFFICE_PATH_BASE + (position * OFFICE_PATH_ITEMS) as u16;

    let manual_path = match engine {
        OfficeEngine::LibreOffice => snap.libreoffice_path.trim(),
        OfficeEngine::OnlyOffice => snap.onlyoffice_path.trim(),
        OfficeEngine::WordCraft => snap.wordcraft_path.trim(),
        _ => "",
    };

    // The pointed-at program is marked only while it is still there: a path that has gone
    // is not the one run, and what is installed answers instead (see `program_in`).
    let manual = !manual_path.is_empty() && Path::new(manual_path).is_file();

    let detected = match engine {
        OfficeEngine::LibreOffice => libreoffice_render::detected_program(),
        _ => cli_office_render::detected_program(engine),
    };
    let detected_label = detected
        .as_deref()
        .map(|path| path_row_label(path, OFFICE_LABEL_BUDGET))
        .unwrap_or_else(|| crate::lang::tr!("tray.not_detected"));
    let manual_label = if manual_path.is_empty() {
        crate::lang::tr!("tray.office_path.none")
    } else {
        path_row_label(Path::new(manual_path), OFFICE_LABEL_BUDGET)
    };

    // The manual row says nothing yet: `(…)` until a program is pointed at, and the pointed-at
    // path after, shortened from the front like the detected row's. It is never greyed —
    // choosing a program that is there is what gives an engine this machine has not detected
    // a program to run, the portable copy being the case detection cannot see — and the dialog
    // behind it can only hand back a program that exists, so picking it can never make the
    // engine a choice naming nothing. The detected row is greyed where nothing was detected:
    // picking it would make this engine the one in force with no program to run, which is the
    // choice a reload puts right (see `office_formats::reset_unavailable_choices`).
    append_labeled_item(
        menu,
        MF_STRING
            | if detected.is_none() {
                MF_GRAYED
            } else {
                MF_ENABLED
            },
        base,
        &detected_label,
    );
    append_labeled_item(menu, MF_STRING, base + 1, &manual_label);

    // The only bullet in this engine's submenu, and only when it is the engine in force:
    // the bullet on the active path row is what says the engine is on, there being no
    // bullet its parent row can carry. Another engine's submenu stays bulletless.
    if snap.office_engine == engine {
        let chosen = if manual { base + 1 } else { base };
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                base as u32,
                (base + 1) as u32,
                chosen as u32,
                MF_BYCOMMAND.0,
            )
        };
    } else {
        for id in [base, base + 1] {
            let _ = unsafe { CheckMenuItem(menu, id as u32, (MF_BYCOMMAND | MF_UNCHECKED).0) };
        }
    }

    let label: Vec<u16> = engine
        .label()
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();

    let _ = menu_guard.append_to(parent, MF_STRING, PCWSTR(label.as_ptr()));
}

/// The ArtCraft trio under one name: the `Enabled` row that chooses the trio as the
/// Office engine, and under it each member's own two path rows.
///
/// `Enabled` is a bullet, not a switch of its own: it is checked exactly while ArtCraft
/// is the engine in force, clicking it makes ArtCraft the engine, and the only way the
/// bullet leaves it is choosing another engine in the menu above — there is no per-engine
/// on/off beside the choice itself, for this engine any more than for the others. The
/// member rows under it only say which program that member runs (see
/// `append_artcraft_path_menu`); picking one never makes the trio the engine.
///
/// The row is greyed where no member's program is here at all: there is nothing to
/// enable. The pickers under it stay reachable either way, the way every engine's does,
/// because pointing one at a program is what gives it one to run.
fn append_artcraft_menu(parent: HMENU, snap: &AppConfig) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    append_labeled_item(
        menu,
        MF_STRING
            | if OfficeEngine::ArtCraft.installed_in(snap) {
                MF_ENABLED
            } else {
                MF_GRAYED
            },
        ID_TRAY_ARTCRAFT_ENABLED,
        &crate::lang::tr!("tray.artcraft_enabled"),
    );

    if snap.office_engine == OfficeEngine::ArtCraft {
        let _ = unsafe {
            CheckMenuItem(
                menu,
                ID_TRAY_ARTCRAFT_ENABLED as u32,
                (MF_BYCOMMAND | MF_CHECKED).0,
            )
        };
    }

    let _ = unsafe { AppendMenuW(menu, MF_SEPARATOR, 0, PCWSTR::null()) };

    for engine in ART_CRAFT_ENGINES {
        append_artcraft_path_menu(menu, snap, engine);
    }

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.artcraft"),
    );
}

/// One ArtCraft member's path rows: the detected program and the picker, saying only
/// which `.exe` the member runs.
///
/// Unlike an engine row above, the bullet here is not the in-force mark — `Enabled`
/// carries that — but the row naming the program in use, detected or pointed at,
/// marked whether the trio is the engine or not, because choosing between the two
/// programs is all these rows are for. Where neither is there, no row is marked and
/// the detected row is greyed, exactly as an engine's own rows read.
fn append_artcraft_path_menu(parent: HMENU, snap: &AppConfig, engine: OfficeEngine) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    let Some(position) = ART_CRAFT_ENGINES
        .iter()
        .position(|listed| *listed == engine)
    else {
        return;
    };
    let base = ID_TRAY_ARTCRAFT_PATH_BASE + (position * OFFICE_PATH_ITEMS) as u16;

    let manual_path = match engine {
        OfficeEngine::WordCraft => snap.wordcraft_path.trim(),
        OfficeEngine::GridCraft => snap.gridcraft_path.trim(),
        OfficeEngine::DeckCraft => snap.deckcraft_path.trim(),
        _ => "",
    };

    let manual = !manual_path.is_empty() && Path::new(manual_path).is_file();
    let detected = cli_office_render::detected_program(engine);
    let detected_label = detected
        .as_deref()
        .map(|path| path_row_label(path, OFFICE_LABEL_BUDGET))
        .unwrap_or_else(|| crate::lang::tr!("tray.not_detected"));
    let manual_label = if manual_path.is_empty() {
        "(…)".to_string()
    } else {
        path_row_label(Path::new(manual_path), OFFICE_LABEL_BUDGET)
    };

    append_labeled_item(
        menu,
        MF_STRING
            | if detected.is_none() {
                MF_GRAYED
            } else {
                MF_ENABLED
            },
        base,
        &detected_label,
    );
    append_labeled_item(menu, MF_STRING, base + 1, &manual_label);

    if manual || detected.is_some() {
        let chosen = if manual { base + 1 } else { base };
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                base as u32,
                (base + 1) as u32,
                chosen as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let label: Vec<u16> = engine
        .label()
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();

    let _ = menu_guard.append_to(parent, MF_STRING, PCWSTR(label.as_ptr()));
}

/// The most characters a path row's path may take: enough for the executable's own name
/// and the folder that says which engine it is, and no more.
pub(super) const OFFICE_LABEL_BUDGET: usize = 52;

/// The `Away Timer` submenu: how long Explorer may be out of reach before an
/// engine set to `Until Away` is let go. The setting it asks
/// about is `afk_timer_seconds`, which keeps its name.
///
/// It is one setting for every engine this app keeps, because the question it answers is
/// about the user rather than about an engine: nothing this app holds is being looked at
/// while no Explorer window is reachable, and which of those engines is worth holding until
/// the user comes back is what the `Until Away` item of each `… TTL` submenu below is for. It
/// is listed longest first, like every other menu of times here, and it marks the time it is
/// on: a value a hand-edited `config.ini` asks for that is not one of these is shown with
/// nothing marked rather than rounded to the nearest.
pub(super) fn append_afk_timer_menu(parent: HMENU, snap: &AppConfig) {
    let seconds = snap.afk_timer_seconds;

    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // The labels are kept for as long as the menu is being filled out, for the reason the
    // idle times' are: `AppendMenuW` is handed a pointer, so the wide strings have to
    // outlive the call that lists them.
    let labels: Vec<Vec<u16>> = AFK_TIMER_CHOICES_SECS
        .iter()
        .map(|choice| {
            afk_timer_label(*choice)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, label) in labels.iter().enumerate() {
        let _ = unsafe {
            AppendMenuW(
                menu,
                MF_STRING,
                (ID_TRAY_AFK_TIMER_BASE + index as u16) as usize,
                PCWSTR(label.as_ptr()),
            )
        };
    }

    if let Some(index) = AFK_TIMER_CHOICES_SECS
        .iter()
        .position(|choice| *choice == seconds)
    {
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                ID_TRAY_AFK_TIMER_BASE as u32,
                (ID_TRAY_AFK_TIMER_BASE + AFK_TIMER_CHOICES_SECS.len() as u16 - 1) as u32,
                (ID_TRAY_AFK_TIMER_BASE + index as u16) as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.away_timer"),
    );
}

/// One `… Engine TTL` submenu: the idle times every engine is offered, with the time the
/// engine is on marked and nothing marked for a time the menu does not offer — which is what a
/// hand-edited `config.ini` can ask for.
///
/// What each item means is its own answer: `Until Away` is `Engine → Away Timer`, which keeps
/// the engine while Explorer is in front of the user and lets it go once it has not been for
/// that long, while a time is how long the engine is kept after its last document whatever the
/// user is doing. `Indefinitely` is never, and `Never (0 seconds)` is as soon as it has drawn
/// one (see `EngineIdle`).
///
/// An engine that is not on the machine at all is greyed out, since there is nothing there
/// to keep.
pub(super) fn append_engine_idle_menu(
    parent: HMENU,
    title: &str,
    base: u16,
    idle: EngineIdle,
    enabled: bool,
) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // The labels are kept for as long as the menu is being filled out, for the same
    // reason the cache labels are: `AppendMenuW` is handed a pointer, so the wide
    // strings have to outlive the call that lists them.
    let labels: Vec<Vec<u16>> = ENGINE_IDLE_CHOICES
        .iter()
        .map(|choice| {
            engine_idle_label(*choice)
                .encode_utf16()
                .chain(std::iter::once(0))
                .collect()
        })
        .collect();

    for (index, label) in labels.iter().enumerate() {
        let _ = unsafe {
            AppendMenuW(
                menu,
                MF_STRING,
                (base + index as u16) as usize,
                PCWSTR(label.as_ptr()),
            )
        };
    }

    if let Some(index) = ENGINE_IDLE_CHOICES
        .iter()
        .position(|choice| *choice == idle)
    {
        let _ = unsafe {
            CheckMenuRadioItem(
                menu,
                base as u32,
                (base + ENGINE_IDLE_CHOICES.len() as u16 - 1) as u32,
                (base + index as u16) as u32,
                MF_BYCOMMAND.0,
            )
        };
    }

    let flags = if enabled {
        MF_STRING
    } else {
        MF_STRING | MF_GRAYED
    };

    let _ = append_translated_submenu(parent, flags, menu_guard, title);
}

/// The `Components` submenu: what this machine has of everything a preview leans on, grouped
/// by what each thing is for.
///
/// A row that is there is marked and reads as any other item does, and picking it does
/// nothing — there is nothing to do about a thing the machine already has. A row that is
/// not there is greyed and cannot be picked at all where there is nowhere to send anyone,
/// and is pickable where the README names a page for it: picking one asks whether to open
/// that page, which is the whole of what this submenu does. What a yes hands over is a link,
/// and the browser the user already has is what opens it (see `open_codec_page`).
///
/// The one thing this submenu can install is the `Install` group beside the four above, and
/// only where `winget` is here to install with: it runs one package install in the background
/// and never fetches a page (see `append_install_menu`).
///
/// A Windows item cannot be both normal-looking and unpickable, so the rows that are
/// present are made inert by having no id at all rather than by being disabled, and the
/// mark they carry is a glyph rather than the checkmark column a menu item can draw —
/// those are the same trade the other way round (see `codec_row_label`).
pub(super) fn append_codecs_menu(menu: HMENU, _snap: &AppConfig) {
    let Some(codecs_menu_guard) = MenuGuard::new() else {
        return;
    };
    let codecs_menu = codecs_menu_guard.handle();

    let video = codecs::video();
    let images = codecs::images();
    let audio = codecs::audio();

    // The groups are numbered as one list, in the order they are read, so that an id says which
    // row was picked without the menu having to be remembered: the same groups are built again,
    // in the same order, when the click arrives (see `codec_row`).
    let audio_base = ID_TRAY_CODEC_BASE + video.len() as u16;
    let images_base = audio_base + audio.len() as u16;
    let engines_base = images_base + images.len() as u16;

    append_codec_group(
        codecs_menu,
        &crate::lang::tr!("tray.codecs.videos"),
        video,
        ID_TRAY_CODEC_BASE,
    );
    append_codec_group(
        codecs_menu,
        &crate::lang::tr!("tray.codecs.audio"),
        audio,
        audio_base,
    );
    append_codec_group(
        codecs_menu,
        &crate::lang::tr!("tray.codecs.images"),
        images,
        images_base,
    );
    append_codec_group(
        codecs_menu,
        &crate::lang::tr!("tray.codecs.engines"),
        codecs::engines(),
        engines_base,
    );

    // Offered only where there is a `winget` to install with: without one the submenu is absent
    // rather than empty, and every row above is the link it has always been.
    if codecs::winget().is_some() {
        append_install_menu(codecs_menu);
    }

    let _ = append_translated_submenu(
        menu,
        MF_STRING,
        codecs_menu_guard,
        &crate::lang::tr!("tray.components"),
    );
}

/// The `Components → Install` submenu: one row per engine this app can install with `winget`, listing
/// the engines this machine is missing.
///
/// Its ids are positions in `codecs::installable`, a table of what can be installed rather than of
/// what is missing, so a row's id still names the same engine after an install has removed it from
/// the list (see `install_engine`). Where an install is in flight, its row says so and no row can be
/// picked: one install at a time is the whole of the guard (see `winget::install`). A machine that
/// has every engine here gets no submenu at all, since it has nothing to install.
fn append_install_menu(parent: HMENU) {
    let in_flight = winget::in_flight();
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();
    let mut listed = 0;

    for (index, row) in codecs::installable().iter().enumerate() {
        if row.available {
            continue;
        }

        let Some(package) = row.winget else {
            continue;
        };

        listed += 1;

        let (label, pickable) = install_row(row.name, package, in_flight);

        let flags = if pickable {
            MF_STRING
        } else {
            MF_STRING | MF_GRAYED
        };

        let id = if pickable {
            ID_TRAY_INSTALL_BASE + index as u16
        } else {
            0
        };

        append_labeled_item(menu, flags, id, &label);
    }

    if listed == 0 {
        return;
    }

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        menu_guard,
        &crate::lang::tr!("tray.install"),
    );
}

/// What one row of the `Components → Install` submenu reads as, and whether it can be picked: the
/// engine being installed says so, and while one is nothing can be picked — one install at a time
/// is the whole of the guard.
///
/// Pure so that both halves of it are checked without a menu: the row in flight is the only one that
/// says it is, and no row is pickable while it is.
pub(super) fn install_row(name: &str, package: &str, in_flight: Option<&str>) -> (String, bool) {
    match in_flight {
        Some(busy) if busy == package => {
            (crate::lang::trf!("tray.installing", name => name), false)
        }
        Some(_) => (name.to_string(), false),
        None => (name.to_string(), true),
    }
}

/// The click on a row of the `Components → Install` submenu: ask whether to install the engine, and set
/// the install going where the answer is yes.
///
/// The row is read from the table again rather than kept from the menu build, the same way a page's
/// row is: what the row says now is what is acted on, so an engine installed by another door in the
/// meantime is one nothing is installed over.
pub(super) fn install_engine(index: u16) {
    let Some(row) = codecs::installable().into_iter().nth(index as usize) else {
        return;
    };

    let Some(id) = row.winget else {
        return;
    };

    if row.available || winget::in_flight().is_some() {
        return;
    }

    if dialogs::confirm_install(row.name, id) {
        winget::install(&row);
    }
}

/// One group of the `Components` submenu, with a row per engine or codec in it.
///
/// `base` is where this group's commands begin in the numbering above.
fn append_codec_group(parent: HMENU, title: &str, rows: Vec<Row>, base: u16) {
    let Some(group_guard) = MenuGuard::new() else {
        return;
    };
    let group = group_guard.handle();

    for (index, row) in rows.iter().enumerate() {
        append_codec_row(group, row, index as u16, base);
    }

    let _ = append_translated_submenu(parent, MF_STRING, group_guard, title);
}

/// One row of a codec group: a row the machine has is inert, and so is a row it is missing that
/// has nowhere to be got from — neither is given an id, so picking one closes the menu and does
/// nothing else. The two are told apart by being grey where the second is: a row cannot be both
/// normal-looking and unpickable, and the cross every missing row carries is what says which of
/// them a row is.
fn append_codec_row(group: HMENU, row: &Row, index: u16, base: u16) {
    let pickable = !row.available && row.link.is_some();

    let flags = if pickable || row.available {
        MF_STRING
    } else {
        MF_STRING | MF_GRAYED
    };

    let id = if pickable { base + index } else { 0 };

    append_labeled_item(group, flags, id, &codec_row_label(row));
}

/// The same for any row that names a program: the path as it stands under `budget` characters,
/// shortened from the front with whole components kept from the end.
pub(super) fn path_row_label(path: &Path, budget: usize) -> String {
    let shown = path.to_string_lossy();

    if shown.chars().count() <= budget {
        return shown.into_owned();
    }

    // The `…` and the separator after it take two of the budget; the rest is the tail.
    let room = budget.saturating_sub(2);
    let mut kept: Vec<&str> = Vec::new();
    let mut width = 0;

    for part in shown.split(['\\', '/']).rev() {
        // One character more where the separator before a component has to be kept with it.
        let cost = part.chars().count() + usize::from(!kept.is_empty());

        if width + cost > room && !kept.is_empty() {
            break;
        }

        width += cost;
        kept.push(part);
    }

    let tail: Vec<&str> = kept.into_iter().rev().collect();

    format!("\u{2026}\\{}", tail.join("\\"))
}

/// What one row of the `Components` submenu is written as: the mark that says whether it is
/// there, and the name of the engine or format.
///
/// The mark is a glyph in the label rather than the checkmark column a menu item can carry,
/// because the two cannot be told apart for the rows that matter: a menu greys a checked
/// item along with everything else about it, so a present row and a missing one would look
/// the same. A glyph is nothing but text, and it stays legible on the row it is on.
///
/// A row that can be picked carries an ellipsis, which is the Windows way of saying a dialog
/// follows — and one does: the question of whether to open the page the thing is got from.
fn codec_row_label(row: &Row) -> String {
    if row.available {
        format!("\u{2714} {}", row.name)
    } else if row.link.is_some() {
        format!("\u{2716} {}\u{2026}", row.name)
    } else {
        format!("\u{2716} {}", row.name)
    }
}

/// The click on a row of the `Components` submenu: ask whether to open the page the thing is
/// installed from, and open it where the answer is yes.
///
/// The row is read again from the machine rather than kept from the menu build, which is
/// what makes an id mean the same thing on both sides: the groups are listed in a fixed
/// order, so the position an id stands for is the position the row is at now. The link is
/// asked of that row for the same reason — a `.heic` arrives in two packages, and which of
/// the two is missing is a fact of this moment rather than of the menu that was built.
pub(super) fn open_codec_page(index: u16) {
    let Some(row) = codec_row(index as usize) else {
        return;
    };

    // A row the machine has offers nothing, and one that was missing when the menu was built
    // and is not anymore is answered the same way: what the row says now is what it is
    // answered with, rather than what it said when the menu was drawn.
    if row.available {
        return;
    }

    let Some(url) = row.link else {
        return;
    };

    if dialogs::confirm_open_page(row.name, url) {
        open_link(url);
    }
}

/// The row the `Components` submenu lists at `index`: the groups read as one list, in the order
/// they are listed, which is the order their commands were handed out in.
fn codec_row(index: usize) -> Option<Row> {
    let mut rows = codecs::video();
    rows.extend(codecs::audio());
    rows.extend(codecs::images());
    rows.extend(codecs::engines());

    rows.into_iter().nth(index)
}

/// What an idle time is called in an `… Engine TTL` submenu: the time, with the one an
/// engine is kept for by default marked. The shortest is the only one that is not a
/// whole minute, and the longest is the only one that is not a whole number of
/// minutes.
pub(super) fn engine_idle_label(idle: EngineIdle) -> String {
    match idle {
        EngineIdle::Away => crate::lang::tr!("tray.engine_idle.away"),
        EngineIdle::Indefinite => crate::lang::tr!("tray.engine_idle.indefinite"),
        EngineIdle::Seconds(0) => crate::lang::tr!("tray.engine_idle.never"),
        EngineIdle::Seconds(seconds) => duration_label(seconds),
    }
}

/// The idle time an item of an `… Engine TTL` submenu stands for, by the position it
/// was listed at. An id past the last time the menu offered is one that is not there.
pub(super) fn engine_idle_at(index: u16) -> Option<EngineIdle> {
    ENGINE_IDLE_CHOICES.get(index as usize).copied()
}

/// What an away time is called in the `Away Timer` submenu: the time, with
/// the one an engine set to `Until Away` is bounded by marked as the default.
///
/// Three of the seven are not a whole number of minutes, and each says itself which one it
/// is — a half of a minute and a quarter of one are what the bottom of the list is for, so
/// they are read as seconds rather than as `0 minutes`.
fn afk_timer_label(seconds: u64) -> String {
    let label = duration_label(seconds);

    default_label(&label, seconds == DEFAULT_AFK_TIMER_SECS)
}

/// A length of time as the menus write it: whole hours and minutes named as one, seconds under a
/// minute counted in seconds, and everything else in minutes — `1 hour`, `1 minute`, `30 seconds`,
/// `5 minutes`. Each is a template of its own so a language may put the number and its unit in
/// its own order rather than inherit English's.
fn duration_label(seconds: u64) -> String {
    match seconds {
        3600 => crate::lang::tr!("tray.duration.one_hour"),
        60 => crate::lang::tr!("tray.duration.one_minute"),
        seconds if seconds < 60 => {
            crate::lang::trf!("tray.duration.seconds", value => seconds.to_string())
        }
        seconds => crate::lang::trf!("tray.duration.minutes", value => (seconds / 60).to_string()),
    }
}

/// The away time an item of the `Away Timer` submenu stands for, by the
/// position it was
/// listed at. An id past the last time the menu offered is one that is not there.
pub(super) fn afk_timer_secs_at(index: u16) -> Option<u64> {
    AFK_TIMER_CHOICES_SECS.get(index as usize).copied()
}
