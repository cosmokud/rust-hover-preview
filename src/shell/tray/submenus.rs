//! One builder per tray submenu, plus the label text for each of its rows.
//!
//! CONTRACT: each builder assigns ids as `base + index` over the setting's choice table in
//! `src/shell/tray/ids.rs` (`ID_TRAY_*_BASE` widths in `define_tray_ids!`). Builders take the
//! held setting as an argument rather than reading `CONFIG`, and a value not in the table
//! (hand-edited `config.ini`) leaves every item unmarked rather than rounding to the nearest.
//! GOTCHA: `append_information_menu` is the exception — Position and Columns resolve an
//! out-of-table value with `.unwrap_or(0)`, marking the first item instead of none.
//!
//! CONTRACT: the `*_at` functions are the decode half of the same layout — a click handler
//! passes `cmd - BASE` and gets `Some(value)` for a listed item, `None` past the table end
//! (no-op in `src/shell/tray/commands/setters.rs` and `src/shell/tray/event_loop.rs`).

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

/// RAII owner for an unattached Win32 `HMENU`; destroys the menu on drop unless attached to a
/// parent menu.
/// CONTRACT: `append_to` ORs `MF_POPUP` and consumes the guard — on success the parent owns the
/// menu (guard disarmed; `handle()` then returns a null `HMENU`), on failure `Drop` destroys it.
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

/// UTF-16, NUL-terminated copy of a menu label as `AppendMenuW` takes it.
/// CONTRACT: caller owns the returned buffer and must keep it alive across the call;
/// `AppendMenuW` copies the text before returning, so nothing outlives that call.
pub(super) fn wide_text(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}

/// Append `guard` as a submenu of `parent` titled `title` (translated text); consumes the guard.
/// CONTRACT: returns whether `AppendMenuW` succeeded; `title` is encoded for this call only
/// (`AppendMenuW` copies it). Callers pass `MF_STRING` — `MenuGuard::append_to` ORs `MF_POPUP`.
pub(super) fn append_translated_submenu(
    parent: HMENU,
    flags: MENU_ITEM_FLAGS,
    guard: MenuGuard,
    title: &str,
) -> bool {
    // GOTCHA: `&` must be doubled as in `append_labeled_item`, or Win32 underlines the next
    // character as a mnemonic instead of drawing a literal ampersand.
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

/// The `MFT_RADIOCHECK` bit as a menu-flag value: the disc a one-of-N choice row carries instead
/// of the tick, distinguishing a choice from a switch (the card menus' equivalent is
/// `src/text/pin_chrome/menu.rs::MenuMark::Bullet`).
/// GOTCHA: Win32 declares it an item-type bit (`MFT_*`), but `AppendMenuW`'s `uFlags` and
/// `MENU_ITEM_FLAGS` share one word, so it is ORed with `MF_CHECKED` / `MF_STRING` like a flag.
pub(super) const MF_RADIOCHECK: MENU_ITEM_FLAGS = MENU_ITEM_FLAGS(MFT_RADIOCHECK.0);

/// One `Timing` delay submenu (`Hover Delay`, `Rehover Delay`, `Settling Delay` under
/// `Timing`): one item per entry of `TIMING_DELAY_CHOICES_MS`, in table order, id
/// `base_id + index`, labeled `tray.ms` with `(Default)` on `default_ms`.
/// CONTRACT: the item equal to `selected_ms` carries `MF_CHECKED | MF_RADIOCHECK`; a held delay
/// not in the table leaves all items unchecked. `default_ms` comes from the caller's `DEFAULT_*`
/// constant (`DEFAULT_HOVER_DELAY_MS` / `DEFAULT_SAME_FILE_REHOVER_DELAY_MS` /
/// `DEFAULT_SETTLING_DELAY_MS`), so moving a default moves the suffix.
/// WHY one builder: the three submenus list the same delays and differ only in the ids
/// (`ID_TRAY_DELAY_BASE` / `ID_TRAY_REHOVER_DELAY_BASE` / `ID_TRAY_SETTLING_DELAY_BASE`).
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

/// Append the default marker to a row label: `tray.default` (`{label} (Default)`) when
/// `is_default`, else `label` unchanged. Distinct from the radio mark, which says what the
/// setting is on now.
/// WHY derived: callers compare against the `DEFAULT_*` constant (or `Settings::default()`) so a
/// moved default moves the suffix. GOTCHA: some labels bake `(Default)` into the `lang/*.json`
/// template instead and skip this helper — `tray.preview_mode.both`,
/// `tray.toggle_target.hover_only`, `tray.engine_idle.away`.
pub(super) fn default_label(label: &str, is_default: bool) -> String {
    if is_default {
        crate::lang::trf!("tray.default", label => label)
    } else {
        label.to_string()
    }
}

/// Append one labeled item with a computed label; `&` is doubled to `&&` and the text encoded
/// UTF-16 + NUL in a local buffer for the `AppendMenuW` call (`AppendMenuW` copies it).
/// CONTRACT: escapes `&` -> `&&`; the direct-`AppendMenuW` loops in this file (avoid, seek, tick,
/// background, end-of-file, document/bitmap/audio scale) encode labels without escaping.
/// `AppendMenuW`'s result is ignored.
pub(super) fn append_labeled_item(menu: HMENU, flags: MENU_ITEM_FLAGS, id: u16, label: &str) {
    // GOTCHA: `&&` is Win32's literal ampersand; a single `&` underlines the next character as a
    // mnemonic. Translated labels can carry an `&` the user never meant as a shortcut.
    let escaped = label.replace('&', "&&");
    let label: Vec<u16> = escaped.encode_utf16().chain(std::iter::once(0)).collect();

    let _ = unsafe { AppendMenuW(menu, flags, id as usize, PCWSTR(label.as_ptr())) };
}

/// Label for one cache-size item (`Disk Cache` / `Memory` submenus).
/// UNIT: `megabytes` and `default_mb` in MB. `megabytes >= 1024` and an exact multiple of 1024
/// renders `tray.gb` (`{megabytes / 1024} GB`); anything else renders `tray.mb`; `(Default)` is
/// added when `megabytes == default_mb`. Default is a parameter because caches start at
/// different sizes (`DEFAULT_*_CACHE_MB` in `src/config/config/defaults.rs`).
/// GOTCHA: a non-multiple above 1024 (never offered by the current tables) reads as MB.
pub(super) fn cache_size_label(megabytes: u32, default_mb: u32) -> String {
    let label = if megabytes >= 1024 && megabytes.is_multiple_of(1024) {
        crate::lang::trf!("tray.gb", value => (megabytes / 1024).to_string())
    } else {
        crate::lang::trf!("tray.mb", value => megabytes.to_string())
    };

    default_label(&label, megabytes == default_mb)
}

/// Spell a pin-key / toggle-key setting for a label: split on `,`, trim each alternative,
/// uppercase its first character, join with `, ` (`mouse3,space` -> `Mouse3, Space`).
/// CONTRACT: chord text (`ctrl+alt+f8`) is kept as written; empty input yields `""`, and a blank
/// segment between commas becomes an empty part in the join. Used by `enable_preview_label`,
/// `toggle_key_menu_label` and `pin_key_alternatives`.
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

/// Label for the root `Enable Preview` row (`ID_TRAY_ENABLE`): `tray.enable_preview`
/// (`Enable Preview ({key})`) with `toggle_key` spelled by `pin_key_label`.
/// XREF: built in `src/shell/tray/menus.rs::populate_context_menu`; the row's checkmark mirrors
/// `AppConfig::toggle_key_switch_is_on`.
pub(super) fn enable_preview_label(toggle_key: &str) -> String {
    crate::lang::trf!("tray.enable_preview", key => pin_key_label(toggle_key))
}

/// Label for one `Performance → Memory → Decode Budget` item: the per-hover read/decode
/// ceiling for one file (`decode_budget_gb`); `DECODE_BUDGET_CHOICES_GB` lists the values.
/// UNIT: `gigabytes` in GB. `< 1.0` renders `tray.mb` (`(gigabytes * 1024.0).round()` MB), else
/// `tray.gb`; `(Default)` is added when `gigabytes == DEFAULT_DECODE_BUDGET_GB` (1.0), an exact
/// `f32` comparison against the table constant.
pub(super) fn decode_budget_label(gigabytes: f32) -> String {
    let label = if gigabytes < 1.0 {
        crate::lang::trf!("tray.mb", value => ((gigabytes * 1024.0).round() as u32).to_string())
    } else {
        crate::lang::trf!("tray.gb", value => gigabytes.to_string())
    };

    default_label(&label, gigabytes == DEFAULT_DECODE_BUDGET_GB)
}

/// Label for one `Performance → Memory → Animated Image` item: the RAM budget for a pinned
/// animation's frame run (`src/ui/preview_window/pin_index.rs::index_room`).
/// UNIT: `megabytes` in MB. `>= 1024` renders `tray.gb` (`megabytes / 1024`, integer division),
/// else `tray.mb`; `(Default)` when equal to `DEFAULT_ANIMATED_WEBP_BUDGET_MB` (512).
pub(super) fn animated_webp_budget_label(megabytes: u32) -> String {
    let label = if megabytes >= 1024 {
        crate::lang::trf!("tray.gb", value => (megabytes / 1024).to_string())
    } else {
        crate::lang::trf!("tray.mb", value => megabytes.to_string())
    };

    default_label(&label, megabytes == DEFAULT_ANIMATED_WEBP_BUDGET_MB)
}

/// `Placement → Avoid` submenu: how far a preview keeps clear of the item it is about
/// (`AvoidMode`), id `base + index` over `AVOID_CHOICES`, radio mark on `avoid_mode`.
/// CONTRACT: a held mode not in `AVOID_CHOICES` leaves every item unmarked; `title` is the
/// translated submenu title (`tray.avoid`).
pub(super) fn append_avoid_menu(parent: HMENU, title: &str, base: u16, avoid_mode: AvoidMode) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers the
    // `PCWSTR`s borrow and stays alive until the loop ends.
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

    // Radio mark only when `avoid_mode` is in `AVOID_CHOICES`; an unlisted value leaves
    // nothing marked rather than marking the nearest way.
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

/// Label for one `Avoid` item: `tray.avoid.off` ("Nothing"), `.filename`, `.filename_column`,
/// `.details`, with `(Default)` on `DEFAULT_AVOID_MODE` (`Filename`).
pub(super) fn avoid_label(mode: AvoidMode) -> String {
    let label = match mode {
        AvoidMode::Off => crate::lang::tr!("tray.avoid.off"),
        AvoidMode::Filename => crate::lang::tr!("tray.avoid.filename"),
        AvoidMode::FilenameColumn => crate::lang::tr!("tray.avoid.filename_column"),
        AvoidMode::Details => crate::lang::tr!("tray.avoid.details"),
    };

    default_label(&label, mode == DEFAULT_AVOID_MODE)
}

/// Label for the `Pin Mode → Update Preview` main switch (`ID_TRAY_PIN_UPDATE`):
/// `tray.follow_selection` ("Follow Selection").
/// CONTRACT: the switch is `AppConfig::pin_update_enabled` — a clicked or keyboard-selected
/// file in a foreground listing replaces the pin's file; pointer hover is the separate
/// `On Hover` row (`pin_update_on_hover`). Built in
/// `src/shell/tray/menus.rs::populate_context_menu`; label asserted in
/// `src/shell/tray/tests.rs`.
pub(super) fn pin_update_label() -> String {
    crate::lang::tr!("tray.follow_selection")
}

/// Label for one `Preview Mode` answer (`PreviewMode` — the first gate, ahead of the toggle-key
/// gate): `tray.preview_mode.{both,hover_promotion,hover_only,pin_only}`.
/// GOTCHA: `Both` reads "Both Mode (Default)" because the suffix is baked into the
/// `tray.preview_mode.both` template, not added by `default_label`; the radio mark comes from
/// `CheckMenuRadioItem` in `src/shell/tray/menus.rs`. The `PinOnly` row is labeled by
/// `pin_only_mode_label` instead (adds the pin key).
pub(super) fn preview_mode_label(mode: PreviewMode) -> String {
    match mode {
        PreviewMode::Both => crate::lang::tr!("tray.preview_mode.both"),
        PreviewMode::HoverPromotion => crate::lang::tr!("tray.preview_mode.hover_promotion"),
        PreviewMode::HoverOnly => crate::lang::tr!("tray.preview_mode.hover_only"),
        PreviewMode::PinOnly => crate::lang::tr!("tray.preview_mode.pin_only"),
    }
}

/// Label for one `Toggle Key` target (`ToggleKeyTarget` — the gate after the preview mode that
/// one toggle-key press flips; forced by `toggle_key_target_in_effect` and greyed outside
/// `Both` mode). Labels: `tray.toggle_target.both` ("Toggle Both Modes"), `.hover_only`
/// ("Toggle Hover Preview Only (Default)"), `.pin_only` ("Toggle Pin Mode Only").
/// GOTCHA: `(Default)` is baked into the `hover_only` template (`DEFAULT_TOGGLE_KEY_TARGET`),
/// not added by `default_label`.
pub(super) fn toggle_key_target_label(target: ToggleKeyTarget) -> String {
    match target {
        ToggleKeyTarget::Both => crate::lang::tr!("tray.toggle_target.both"),
        ToggleKeyTarget::HoverOnly => crate::lang::tr!("tray.toggle_target.hover_only"),
        ToggleKeyTarget::PinOnly => crate::lang::tr!("tray.toggle_target.pin_only"),
    }
}

/// Label for the `Toggle Key` submenu title: `tray.toggle_key` (`Toggle Key ({key})`) with the
/// key spelled by `pin_key_label`; caller `src/shell/tray/menus.rs::populate_context_menu`.
pub(super) fn toggle_key_menu_label(toggle_key: &str) -> String {
    crate::lang::trf!("tray.toggle_key", key => pin_key_label(toggle_key))
}

/// Label for the `Preview Mode → Pin Mode Only` row: `tray.pin_only_with_key`
/// (`Pin Mode Only ({keys})`) built from `pin_key_alternatives`, or `tray.pin_only`
/// ("Pin Mode Only") when the setting holds no alternative. Default `mouse3,space` reads
/// "Pin Mode Only (Space, Mouse3)".
/// CONTRACT: the root `Pin Mode` submenu title carries no key (`tray.pin_mode`).
pub(super) fn pin_only_mode_label(pin_key: &str) -> String {
    match pin_key_alternatives(pin_key) {
        Some(keys) => crate::lang::trf!("tray.pin_only_with_key", keys => keys),
        None => crate::lang::tr!("tray.pin_only"),
    }
}

/// Split `pin_key` for a label: keyboard alternatives first, mouse buttons after, each trimmed
/// and spelled by `pin_key_label`; `None` when no non-empty alternative exists (blank or
/// whitespace input yields `None`).
/// CONTRACT: an alternative counts as mouse only when its main key (last `+`-separated token)
/// starts with `mouse` after lowercasing, so `ctrl+mouse4` is mouse and `mouse3+space` is
/// keyboard.
fn pin_key_alternatives(pin_key: &str) -> Option<String> {
    let mut keyboard: Vec<&str> = Vec::new();
    let mut mouse: Vec<&str> = Vec::new();
    for alternative in pin_key.split(',') {
        let alternative = alternative.trim();
        if alternative.is_empty() {
            continue;
        }
        // The last token of an alternative is its main key (`src/shell/key_binding.rs`), so it
        // decides mouse vs keyboard: `ctrl+mouse4` is a mouse alternative, `mouse3+space` a
        // keyboard one.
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

/// Label for the `Pin Mode → Shortcuts` submenu title: `tray.shortcuts_with_key`
/// (`Shortcuts ({keys})`) from `pin_key_alternatives`, or `tray.shortcuts` ("Shortcuts") when
/// the setting holds no alternative.
pub(super) fn pin_shortcuts_menu_label(pin_key: &str) -> String {
    match pin_key_alternatives(pin_key) {
        Some(keys) => crate::lang::trf!("tray.shortcuts_with_key", keys => keys),
        None => crate::lang::tr!("tray.shortcuts"),
    }
}

/// Label for one `Navigation` choice: `PinNavFileTypes::All` -> `tray.pin_nav.all`
/// ("All Files": every file `kind_of` claims in the folder), `Category` -> `tray.pin_nav.category`
/// ("Same Category": only files whose `NavCategory` equals the anchor's).
/// XREF: `src/ui/preview_window/pin_navigation.rs::list_for`.
pub(super) fn pin_nav_label(types: PinNavFileTypes) -> String {
    match types {
        PinNavFileTypes::All => crate::lang::tr!("tray.pin_nav.all"),
        PinNavFileTypes::Category => crate::lang::tr!("tray.pin_nav.category"),
    }
}

/// One `Navigation` anchor submenu (Image / Video / Audio / Others): two rows (`all_id`,
/// `category_id`), `MF_CHECKED | MF_RADIOCHECK` on the chosen `PinNavFileTypes`, `(Default)`
/// on `default`; attached to `parent` under `title`.
/// CONTRACT: per-item flags, not `CheckMenuRadioItem`; the ids are fixed constants, not a range.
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

/// `Pin Mode → Navigation` submenu: four anchors in menu order — Image, Video, Audio, Others —
/// each with its own `All Files` / `Same Category` pair (`append_pin_nav_anchor`).
/// XREF: the walk is anchored on the first file pinned
/// (`src/ui/preview_window/pin_navigation.rs::list_for`) and per-anchor switches are read in
/// `nav_mode_for`; GOTCHA: a sound's walk is forced to `Category` while its playlist band is open
/// without changing the `pin_nav_audio` setting.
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

/// Label for the `QoL` submenu's single row: `tray.pin_ctrl_right_click`
/// ("Plain Right Click Navigates").
/// CONTRACT: the switch (`pin_ctrl_right_click_menu`) only changes what a plain right-click
/// does; on a page that has a menu, `Ctrl`+right-click opens it either way
/// (`src/ui/preview_window/pin_menu.rs::pin_right_click_answer`).
pub(super) fn pin_ctrl_right_click_menu_label() -> String {
    crate::lang::tr!("tray.pin_ctrl_right_click")
}

/// `Pin Mode → QoL` submenu (below `Minimize` in `src/shell/tray/menus.rs`): one check row,
/// `ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU` (`pin_ctrl_right_click_menu`, default false).
/// CONTRACT: on, a plain right-click on the pin's body navigates — left ninth previous, right
/// ninth next, middle band toggles maximize — and `Ctrl`+right-click opens the menu; off, plain
/// right-click opens it. GOTCHA: caption, sound card, text pages and a Full Mode Chromium PDF
/// body keep the normal right-click menu in either state, while a transport bar answers nothing
/// there (`src/ui/preview_window/pin_menu.rs::pin_right_click_answer` returns `None`).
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

/// Label for one `Information → Verbosity → Pin Mode` row:
/// `tray.info.filename_only` / `.standard` / `.verbose`, `(Default)` on `DEFAULT_PIN_INFO_MODE`
/// (`Standard`).
pub(super) fn pin_info_mode_label(mode: PinInfoMode) -> String {
    let label = match mode {
        PinInfoMode::FilenameOnly => crate::lang::tr!("tray.info.filename_only"),
        PinInfoMode::Standard => crate::lang::tr!("tray.info.standard"),
        PinInfoMode::Verbose => crate::lang::tr!("tray.info.verbose"),
    };

    default_label(&label, mode == DEFAULT_PIN_INFO_MODE)
}

/// Rows of `Information → Verbosity → Pin Mode` (`PinInfoMode`): how much a pinned window's
/// caption says after the file's name — `Filename Only`, `Standard` (default: kind, size, video
/// length, pixel dimensions), `Verbose` (adds aspect ratio, codec/frame rate/bitrate, pixel
/// format/bit depth, EXIF summary, modified date).
/// CONTRACT: one `CheckMenuRadioItem` group over the contiguous ids
/// `ID_TRAY_PIN_INFO_FILENAME_ONLY..=ID_TRAY_PIN_INFO_VERBOSE`; every row is plain `MF_STRING`
/// (no per-item check flags).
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

/// Label for one `Information → Verbosity → Hover Preview` row: `tray.info.standard` /
/// `.verbose` / `.extremely_detailed` ("More Verbose"), `(Default)` on `DEFAULT_HOVER_INFO_MODE`
/// (`Standard`).
pub(super) fn hover_info_mode_label(mode: HoverInfoMode) -> String {
    let label = match mode {
        HoverInfoMode::Standard => crate::lang::tr!("tray.info.standard"),
        HoverInfoMode::Verbose => crate::lang::tr!("tray.info.verbose"),
        HoverInfoMode::ExtremelyDetailed => crate::lang::tr!("tray.info.extremely_detailed"),
    };

    default_label(&label, mode == DEFAULT_HOVER_INFO_MODE)
}

/// Label for one `Information` hover-chrome style row (`HoverChromeBar`): `tray.information.*`
/// templates, `(Default)` on `DEFAULT_HOVER_CHROME_BAR` (`None`).
/// CONTRACT: `InfoPanel` returns `tray.information.info_panel` — the same text as the `Info Panel`
/// submenu title — and applies no default mark (the default is `None`, a sibling row).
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

/// Label for one `Info Panel → Columns → Horizontal/Vertical` row (`InfoPanelMode`):
/// `tray.information.info_panel_single_line` / `_one_column` .. `_five_columns`.
/// CONTRACT: no `(Default)` suffix — the default hover chrome is `HoverChromeBar::None`, a
/// sibling row in `Information`, not a panel mode.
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

/// Label for one `Info Panel → Position` row (`InfoPanelPosition`):
/// `tray.information.info_panel_position_{best,top,bottom,left,right}`, `(Default)` on
/// `DEFAULT_INFO_PANEL_POSITION` (`Best`).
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

/// Decode one `Info Panel → Position` click: `index = cmd - ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE`
/// into `InfoPanelPosition::ALL` (menu order); `None` past the last item (no-op).
/// XREF: click arm in `src/shell/tray/event_loop.rs`.
pub(super) fn info_panel_position_at(index: u16) -> Option<InfoPanelPosition> {
    InfoPanelPosition::ALL.get(index as usize).copied()
}

/// Decode one `Info Panel → Columns` click on one side: `horizontal = true` for the top/bottom
/// side (`ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE`, `InfoPanelMode::ALL`, 6 items), `false`
/// for the left/right side (`ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE`, `InfoPanelMode::VERTICAL`,
/// 5 items, no `SingleLine`). `index = cmd - BASE`; `None` past the table end (no-op).
/// XREF: click arms in `src/shell/tray/event_loop.rs`.
pub(super) fn info_panel_mode_at(horizontal: bool, index: u16) -> Option<InfoPanelMode> {
    InfoPanelMode::offered(horizontal)
        .get(index as usize)
        .copied()
}

/// Root `Information` submenu: `Verbosity` (`Hover Preview` and `Pin Mode` halves, each a radio
/// group on `HoverInfoMode` / `PinInfoMode`), separator, then the exclusive hover-chrome choice
/// (`HoverChromeBar`, `HoverInfoMode`, `InfoPanelStyle`): `Chrome Bar`,
/// `Chrome Bar (Transparent)`, the `Info Panel` popup, `None` (default).
/// ORDER of the `Info Panel` submenu: `Persist in Pin Mode` switch, `Position` popup
/// (`InfoPanelPosition::ALL`), `Columns` popup with `Horizontal` (6 modes) then `Vertical`
/// (5 modes; `for_vertical` coerces `SingleLine` to `OneColumn`).
/// CONTRACT: only one of the four hover-chrome rows is marked — a bar row or `None` carries
/// `MF_CHECKED | MF_RADIOCHECK`; when the panel is in force the three flat rows are unchecked and
/// the `Info Panel` popup row is checked by position (`CheckMenuItem`, `MF_BYPOSITION`).
/// GOTCHA: Position/Columns resolve an out-of-table value with `.unwrap_or(0)` (first item marked).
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

    // ORDER: Chrome Bar and Chrome Bar (Transparent) rows, then the Info Panel popup, then None.
    // GOTCHA: no `CheckMenuRadioItem` range here — the panel popup sits between the flat rows and
    // carries no command id; bars/None mark themselves with `MF_CHECKED | MF_RADIOCHECK`, while
    // the panel leaves those three unchecked and is checked by position after it is appended.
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

/// Label for one `Pin Mode → Shortcuts` reach radio (`PinShortcutsMode`):
/// `tray.pin_shortcuts_global_mode` ("Global Mode"), `_explorer_only` ("Explorer Only"),
/// `_in_focus_only` ("In-Focus Only"), `(Default)` on `DEFAULT_PIN_SHORTCUTS_MODE` (`InFocusOnly`).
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

/// `Pin Mode → Shortcuts` submenu (between `Always on Top` and `Out of Focus`).
/// ORDER: three reach radios — `Global Mode` (pin key answers a standing pin or restores a
/// bubble from any foreground window), `Explorer Only` (only while a supported listing is
/// foreground), `In-Focus Only` (default: only the focused pin/bubble, or a listing with a
/// focused followed item in its file view; toolbar/navigation/address bars and empty folders do
/// not count, in `Pin Mode Only` and `Both Mode` alike) — separator, `Prioritize Shortcuts`
/// switch (default off: a media pin's play/pause Space and a Chromium PDF page's Space stay the
/// file's; on, the pin key wins where they collide and those conflicting shortcuts are disabled;
/// a text field's Space is never taken), then `Affect Always On Top` switch (default on, applies
/// to all three modes: on, the mode also reaches an unfocused always-on-top pin; off, that pin
/// answers only while focused). A detached window is immune to all three modes regardless.
/// XREF: `src/config/config/setting_types.rs::PinShortcutsMode`,
/// `src/ui/preview_window/pin_lifecycle.rs::shortcut_reaches_the_pin`.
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

/// Label for one `Pin Mode → Minimize` row (`PinMinimizeTo`): `tray.pin_minimize.bubble`
/// ("To Bubble") / `.taskbar` ("To Taskbar"), `(Default)` on `DEFAULT_PIN_MINIMIZE_TO` (`Bubble`).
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

/// Label for the two `Pin Mode → Out of Focus` radios (`PinOutOfFocus`):
/// `tray.pin_out_of_focus.nothing` ("Nothing", default) / `.close` ("Close"), `(Default)` on
/// `DEFAULT_PIN_OUT_OF_FOCUS`.
pub(super) fn pin_out_of_focus_label(choice: PinOutOfFocus) -> String {
    let label = match choice {
        PinOutOfFocus::Nothing => crate::lang::tr!("tray.pin_out_of_focus.nothing"),
        PinOutOfFocus::Close => crate::lang::tr!("tray.pin_out_of_focus.close"),
    };

    default_label(&label, choice == DEFAULT_PIN_OUT_OF_FOCUS)
}

/// Label for the `Remember Level` switch (`ID_TRAY_REMEMBER_VIDEO_VOLUME` /
/// `ID_TRAY_REMEMBER_AUDIO_VOLUME`): whether releasing a pin's volume knob writes that level
/// back to `video_volume` / `audio_volume` for later hovers and keeps it across pin file swaps
/// (`remember_video_volume` / `remember_audio_volume`, default true). Detached windows never
/// write it. Text: `tray.remember_volume` ("Remember Level").
pub(super) fn remember_volume_label() -> String {
    crate::lang::tr!("tray.remember_volume")
}

/// Label for the root update row (`ID_TRAY_UPDATE`), shown only while `check_for_updates` is on
/// and `updates::available()` is `Some`: `tray.update_available` (`Update Available (v{version})`),
/// or `tray.update_available_portable` (`... — Download the Portable Zip`) in a portable run.
pub(super) fn update_available_label(version: &str) -> String {
    // GOTCHA: a portable run cannot use the NSIS installer (it installs under the user's local
    // app-data folder, not beside the exe), so `ID_TRAY_UPDATE` in portable mode opens the release
    // page (`src/app/updates.rs::install` returns false without running anything).
    if crate::paths::portable() {
        return crate::lang::trf!("tray.update_available_portable", version => version);
    }
    crate::lang::trf!("tray.update_available", version => version)
}

/// Label for the root `System` submenu title: `tray.system` (`System (v{version})`), called with
/// `env!("CARGO_PKG_VERSION")` in `src/shell/tray/menus.rs::populate_context_menu`.
pub(super) fn system_menu_label(version: &str) -> String {
    crate::lang::trf!("tray.system", version => version)
}

/// `Preview Settings → Audio → Seek` submenu (hover setting `audio_seek`, default `Remember`):
/// where in a file a hovered sound starts playing.
/// CONTRACT: `ID_TRAY_AUDIO_SEEK_BASE` + `AUDIO_SEEK_CHOICES` order, labels from `audio_seek_label`
/// (`DEFAULT_AUDIO_SEEK` gets `(Default)`). Caller: `src/shell/tray/menus.rs` (`tray.seek`).
pub(super) fn append_seek_menu_renamed(parent: HMENU, title: &str, seek: AudioSeek) {
    append_seek_menu(
        parent,
        title,
        ID_TRAY_AUDIO_SEEK_BASE,
        audio_seek_label,
        seek,
    );
}

/// `Preview Settings → Audio → Pin Mode → Seek` submenu (pinned setting
/// `pin_mode_audio_seek`, default `Start`): where in a file a pinned sound starts playing.
/// CONTRACT: `ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE` + `AUDIO_SEEK_CHOICES` order, labels from
/// `pin_mode_audio_seek_label` (`DEFAULT_PIN_MODE_AUDIO_SEEK` gets `(Default)`). Appended by the
/// audio caller into the `HMENU` returned by `append_pin_mode_menu` (`tray.seek`).
pub(super) fn append_pin_seek_menu_renamed(parent: HMENU, title: &str, seek: AudioSeek) {
    append_seek_menu(
        parent,
        title,
        ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE,
        pin_mode_audio_seek_label,
        seek,
    );
}

/// Shared builder for the two seek submenus (`append_seek_menu_renamed`,
/// `append_pin_seek_menu_renamed`): one row per `AUDIO_SEEK_CHOICES` entry in table order, id
/// `base + index`, label from `label(way)`, submenu attached to `parent` under `title`.
/// CONTRACT: `CheckMenuRadioItem(base..=base + len - 1)` only when `seek` is in the table; an
/// unlisted value leaves nothing marked. Labels are encoded without `&` escaping.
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

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers the
    // `PCWSTR`s borrow and stays alive until the loop ends.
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

    // Radio mark only when `seek` is in `AUDIO_SEEK_CHOICES`; an unlisted value leaves nothing
    // marked rather than marking the nearest way.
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

/// Label for one seek choice: `tray.audio_seek.{remember,start,middle,random}` ->
/// `Remember`, `From the Start`, `From the Middle`, `Random`, `(Default)` when `seek == default`.
/// WHY worded "From the Start" / "From the Middle": the submenu asks where the needle drops,
/// not where the sound is.
fn seek_label(seek: AudioSeek, default: AudioSeek) -> String {
    let label = match seek {
        AudioSeek::Remember => crate::lang::tr!("tray.audio_seek.remember"),
        AudioSeek::Start => crate::lang::tr!("tray.audio_seek.start"),
        AudioSeek::Middle => crate::lang::tr!("tray.audio_seek.middle"),
        AudioSeek::Random => crate::lang::tr!("tray.audio_seek.random"),
    };

    default_label(&label, seek == default)
}

/// `fn` pointer for the hover seek submenu: `seek_label(seek, DEFAULT_AUDIO_SEEK)` (`Remember`
/// gets `(Default)`, unlike the pinned submenu's `Start`).
pub(super) fn audio_seek_label(seek: AudioSeek) -> String {
    seek_label(seek, DEFAULT_AUDIO_SEEK)
}

/// `fn` pointer for the pinned seek submenu: `seek_label(seek, DEFAULT_PIN_MODE_AUDIO_SEEK)`
/// (`Start` gets `(Default)`; the hover submenu marks `Remember` instead).
pub(super) fn pin_mode_audio_seek_label(seek: AudioSeek) -> String {
    seek_label(seek, DEFAULT_PIN_MODE_AUDIO_SEEK)
}

/// The `Preview Settings → Video → Loop` / `Audio → Loop` check row: whether a hovered film
/// (`video_loop`) or sound (`audio_loop`) loops at end of file (off: plays once and stops;
/// pinned loops use `PinEndOfFile` instead). Plain `MF_CHECKED` switch, no radio bit; `(Default)`
/// on `default` (`DEFAULT_VIDEO_LOOP` / `DEFAULT_AUDIO_LOOP`, both true). Single id handed in
/// (`ID_TRAY_VIDEO_LOOP` / `ID_TRAY_AUDIO_LOOP`), not a range.
pub(super) fn append_loop_item(menu: HMENU, loop_id: u16, looping: bool, default: bool) {
    append_labeled_item(
        menu,
        MF_STRING | if looping { MF_CHECKED } else { MF_UNCHECKED },
        loop_id,
        &default_label(&crate::lang::tr!("tray.loop"), default),
    );
}

/// The `Pause on Minimize` check row under `Preview Settings → Video → Pin Mode` and
/// `Audio → Pin Mode`: whether collapsing a pin to its bubble or taskbar button pauses a playing
/// video (`pin_pause_video`) or sound (`pin_pause_audio`) and resumes at the same second when
/// restored (default true for both; plain `MF_CHECKED` switch, no default suffix).
/// XREF: `src/shell/tray/commands/toggles.rs::{toggle_pin_pause_video, toggle_pin_pause_audio}`;
/// `src/ui/preview_window/pin_bubble.rs::settle_bubble_playback`.
pub(super) fn append_pause_minimized_item(menu: HMENU, pause_id: u16, pause: bool) {
    append_labeled_item(
        menu,
        MF_STRING | if pause { MF_CHECKED } else { MF_UNCHECKED },
        pause_id,
        &crate::lang::tr!("tray.pause_on_minimize"),
    );
}

/// `Preview Settings → Audio → Pin Mode → Playlist` submenu: two checked switches for a pinned
/// sound's playlist band (the folder's sounds listed under the card).
/// Rows: `always_open_id` — `Always Open Playlist`, a sound taken up pinned comes up with the
/// band only if none is open yet (`DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN`, false);
/// `follows_id` — `Camera Follows on Seek`, the band scrolls to the row the walk stepped onto
/// (`DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS`, true). Both carry `(Default)` from `default_label`.
/// XREF: `src/shell/tray/commands/setters.rs::toggle_pin_playlist_always_open`,
/// `src/shell/tray/commands/setters.rs::toggle_pin_camera_follows`,
/// `src/ui/preview_window/pin_playlist.rs`.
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

/// The `Shuffle` check row under `Preview Settings → Image / Video / Audio → Pin Mode`:
/// whether a pinned preview's walk steps through a shuffled playlist instead of folder order.
/// CONTRACT: on, `next`/`previous` both walk one shuffled permutation of the folder's kind list
/// (each file once before a reshuffle); off, folder order. It governs `End of File`'s `Jump`
/// (`PinEndOfFile::Continue`), caption next/previous and forward keys alike; a hover has no walk,
/// so the row lives only in `Pin Mode`. `default` is `DEFAULT_PIN_MODE_{IMAGE,VIDEO,AUDIO}_SHUFFLE`
/// (all false). XREF: `src/shell/tray/commands/setters.rs::toggle_pin_shuffle`,
/// `src/ui/preview_window/pin_walk.rs`.
pub(super) fn append_shuffle_item(menu: HMENU, shuffle_id: u16, shuffle: bool, default: bool) {
    append_labeled_item(
        menu,
        MF_STRING | if shuffle { MF_CHECKED } else { MF_UNCHECKED },
        shuffle_id,
        &default_label(&crate::lang::tr!("tray.shuffle"), default),
    );
}

/// `Preview Settings → Image → Apply Metadata` submenu: one switch row per metadata family —
/// `EXIF`, `IPTC`, `XMP`, `C2PA`, `MakerNotes`, `ICC Color Profile` (label from
/// `tray.metadata.icc`); `(Default)` per `Settings::default()` (EXIF on, other five off).
/// CONTRACT: the six rows are fixed whatever the hovered file holds. Parsers always read every
/// family; the switches only gate listing on the details card, orientation/ICC application and
/// `MetadataKind::enabled` (`src/formats/metadata.rs::Settings`).
/// WHY EXIF defaults on: orientation lives there, and a sideways picture would otherwise draw
/// sideways.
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
    // `tray.metadata.icc` ("ICC Color Profile") is the one family whose label is translated;
    // the other five are proper names used literally.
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

/// `Preview Settings → Video → Pin Mode → End of File` and `Audio → Pin Mode → End of File`:
/// what a pinned film or sound does at the end of its pass (`PinEndOfFile`).
/// CONTRACT: one radio group over `PIN_END_OF_FILE_CHOICES` at `base + index`; the choice equal
/// to `end_of_file` gets `CheckMenuRadioItem`, an unlisted value marks nothing. Labels from
/// `end_of_file_label(choice, default)`; `(Default)` per kind's `DEFAULT_PIN_MODE_*_END_OF_FILE`
/// (both `Loop`).
/// The three answers: `Pause` holds at the start (film rewound to first frame; sound stopped at
/// 0 with a play button), `Loop` replays the same file, `Continue` (label `Jump`) asks the pin's
/// walk for its next file — filtered by the anchor's `PinNavFileTypes` and the kind's `Shuffle`
/// row. One builder serves both kinds; `base` (`ID_TRAY_PIN_MODE_VIDEO_END_OF_FILE_BASE` /
/// `..._AUDIO_END_OF_FILE_BASE`) selects the setting on click (`set_pin_end_of_file`).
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

/// `Preview Settings → Video → Pin Mode` / `Audio → Pin Mode` submenu: the rows a pinned
/// preview owns — `Pause on Minimize`, `Shuffle`, and the `End of File` submenu, in that order
/// (`append_pause_minimized_item`, `append_shuffle_item`, `append_end_of_file_menu`).
/// CONTRACT: returns the popup's `HMENU` after it is attached to `parent` (`None` if creating or
/// attaching failed, in which case the guard drops and destroys it), so the audio caller can
/// append the `Seek` and `Playlist` submenus into it; the video caller ignores the return.
#[allow(clippy::too_many_arguments)] // One argument per row/setting (ids, state, defaults); a struct would exist only for this one call.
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

/// Label for one end-of-file choice: `tray.end_of_file.pause` ("Pause"), `.loop` ("Loop"),
/// `.continue` ("Jump"), `(Default)` when `end_of_file == default`.
pub(super) fn end_of_file_label(end_of_file: PinEndOfFile, default: PinEndOfFile) -> String {
    let label = match end_of_file {
        PinEndOfFile::Pause => crate::lang::tr!("tray.end_of_file.pause"),
        PinEndOfFile::Loop => crate::lang::tr!("tray.end_of_file.loop"),
        PinEndOfFile::Continue => crate::lang::tr!("tray.end_of_file.continue"),
    };

    default_label(&label, end_of_file == default)
}

/// Decode one `End of File` click: `index = cmd - base` into `PIN_END_OF_FILE_CHOICES`;
/// `None` past the table end (no-op in `set_pin_end_of_file`,
/// `src/shell/tray/commands/setters.rs`).
pub(super) fn end_of_file_at(index: u16) -> Option<PinEndOfFile> {
    PIN_END_OF_FILE_CHOICES.get(index as usize).copied()
}

/// `Performance → Explorer Poll` submenu: the hook loop's tick rate while Explorer has focus
/// (`tick_ms`, default `DEFAULT_TICK_MS` 15 ms, clamped 8..=1000; trades move latency against
/// CPU). One item per `TICK_CHOICES_MS` entry, id `base + index`, labels from `tick_label`.
/// CONTRACT: radio mark only when `tick_ms` is in the table; an unlisted value marks nothing.
pub(super) fn append_tick_menu(parent: HMENU, title: &str, base: u16, tick_ms: u64) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers the
    // `PCWSTR`s borrow and stays alive until the loop ends.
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

    // Radio mark only when `tick_ms` is in `TICK_CHOICES_MS`; an unlisted value marks nothing
    // rather than the nearest rate.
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

/// Label for one tick rate: `tray.ms` (`{value} ms`), `(Default)` when `tick_ms == DEFAULT_TICK_MS`.
fn tick_label(tick_ms: u64) -> String {
    default_label(
        &crate::lang::trf!("tray.ms", value => tick_ms.to_string()),
        tick_ms == DEFAULT_TICK_MS,
    )
}

/// One kind's half of the `Background` submenu (`Image`, `Vector`, `HTML`, `Font`, `DDS`,
/// `Design`; also used for `Image → Pin Mode → Zoom Background`): one item per `choices` entry,
/// id `base + index`, label from `background_label(choice, default)`.
/// CONTRACT: `choices` is per-half — `BACKGROUND_CHOICES` (4), `HTML_BACKGROUND_CHOICES` (3, no
/// Transparent), `DDS_BACKGROUND_CHOICES` (2, Black/White), `ZOOM_BACKGROUND_CHOICES` (3, no
/// Transparent). The item equal to `background` carries `MF_CHECKED | MF_RADIOCHECK`; an
/// unlisted held value leaves nothing marked. `default` is that kind's `DEFAULT_*_BACKGROUND`.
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

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers the
    // `PCWSTR`s borrow and stays alive until the loop ends.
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

/// Label for one backdrop choice: `tray.background.{transparent,black,white,checkerboard}`
/// ("Transparent", "Black", "White", "Checkerboard" — the `config.ini` spellings capitalized),
/// `(Default)` when `background == default`.
/// CONTRACT: `default` is the kind's own `DEFAULT_*_BACKGROUND` (Image/Vector/Design
/// `Checkerboard`; HTML/Font/DDS `White`; Zoom `Black`), passed in rather than baked in.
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

/// Decode the shared `Background` click (`index = cmd - base`) into `BACKGROUND_CHOICES`;
/// `None` past the table end (no-op in `src/shell/tray/commands/setters.rs`). Used by the four
/// halves that offer all four choices (Image, Vector, Font, Design).
pub(super) fn background_at(index: u16) -> Option<TransparentBackground> {
    BACKGROUND_CHOICES.get(index as usize).copied()
}

/// Decode a `Background → DDS` click into `DDS_BACKGROUND_CHOICES` (Black, White only);
/// `None` past the table end.
pub(super) fn dds_background_at(index: u16) -> Option<TransparentBackground> {
    DDS_BACKGROUND_CHOICES.get(index as usize).copied()
}

/// Decode a `Background → HTML` click into `HTML_BACKGROUND_CHOICES` (White, Black,
/// Checkerboard — no Transparent; a page is never drawn over transparency); `None` past the end.
pub(super) fn html_background_at(index: u16) -> Option<TransparentBackground> {
    HTML_BACKGROUND_CHOICES.get(index as usize).copied()
}

/// Decode a `Zoom Background` click into `ZOOM_BACKGROUND_CHOICES` (Black, White, Checkerboard
/// — no Transparent: the band is filled by the window rather than looked through, since the
/// window is layered and hit-tested by the shape of its pixels); `None` past the table end.
pub(super) fn zoom_background_at(index: u16) -> Option<TransparentBackground> {
    ZOOM_BACKGROUND_CHOICES.get(index as usize).copied()
}

/// Display-share submenu builder for `Scaling → Vector`, `Text`, `Ebook`, `Document`, `Font`,
/// `Design` and `3D`: shares of the display room the page/scene is laid out in
/// (`DOCUMENT_SCALE_CHOICES`: `FitToScreen`, then `Percent(75/50/25/10)`).
/// ORDER: opens with `append_by_screen_info_row` (greyed id-0 `By Screen` row between
/// separators), then one row per choice at `base + index`, `MF_CHECKED | MF_RADIOCHECK` on the
/// choice equal to `scale`, labels from `document_scale_label(choice, default)` (`(Default)` on
/// `default`: all `FitToScreen` except Font `Percent(50)`).
/// CONTRACT: a held share not in the table leaves nothing marked (hand-edited `config.ini`).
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

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers
    // the `PCWSTR`s borrow and stays alive until the loop ends.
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

/// `By Screen` group row opening `Scaling -> Image/Video/Animated/Audio` and the
/// document-scale submenus, bracketed by separators: names a group, offers nothing.
/// CONTRACT: `MF_GRAYED`, id 0 — a click reports command 0, ignored by the `WM_COMMAND`
/// `_ => {}` arm (`src/shell/tray/event_loop.rs`). Same id-0 trick as `append_codecs_menu`'s
/// normal-looking present rows, but visibly greyed here.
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

/// `By Own Size` group row, inserted before the first `PreviewScale::Percent` choice of
/// `BITMAP_SCALE_CHOICES` (`append_bitmap_scale_menu`), bracketed by separators: the shares
/// below are of the bitmap's own pixels rather than of the display.
/// CONTRACT: `MF_GRAYED`, id 0; same no-command treatment as `append_by_screen_info_row`.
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

/// `Scaling -> Image/Video/Animated` submenu builder: marks the share the setting is on and
/// leaves nothing marked for a value not in `BITMAP_SCALE_CHOICES` (hand-edited `config.ini`).
/// `default` is the setting's `DEFAULT_*` constant; its label carries `(Default)`.
///
/// ORDER: `By Screen` row, then `BITMAP_SCALE_CHOICES` in table order with a `By Own Size` row
/// inserted before the first `Percent` choice. Ids are `base + index` for every choice (both
/// info rows carry id 0); `CheckMenuRadioItem` spans `base..=base + len - 1`, so the groups
/// share one id run. Click -> `bitmap_scale_at` (`src/shell/tray/commands/setters.rs`).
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

    // First `Percent` choice = start of the own-size group; `By Own Size` row is inserted
    // before it. `FitToScreen`/`FitToScreenReduced` entries above it are display-room shares.
    let own_size_begin = BITMAP_SCALE_CHOICES
        .iter()
        .position(|choice| matches!(choice, PreviewScale::Percent(_)))
        .unwrap_or(BITMAP_SCALE_CHOICES.len());

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers
    // the `PCWSTR`s borrow and stays alive until the loop ends.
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

    // `CheckMenuRadioItem` over the whole id run `base..=base + len - 1`; a setting value not
    // in the table leaves nothing marked rather than marking the nearest share. Ids stay
    // contiguous across the `By Own Size` row because info rows take id 0, not an index.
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

/// `Scaling -> Audio` submenu: shares of the display room a sound's card is laid out over
/// (`src/ui/preview_window/dimensions.rs::audio_box_room`), not of the file's own size.
/// Shares come from `AUDIO_SCALE_CHOICES` (all `Percent`), labels from `document_scale_label`;
/// the checked share is `MF_CHECKED | MF_RADIOCHECK`, and a value outside the table leaves
/// nothing marked (hand-edited `config.ini`). Opens with the `By Screen` row.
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

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers
    // the `PCWSTR`s borrow and stays alive until the loop ends.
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

/// Label for one `BITMAP_SCALE_CHOICES` share.
/// CONTRACT: `FitToScreenReduced(n) | Percent(n)` -> `tray.percent` (`{n}%`); the `By Screen`
/// / `By Own Size` group rows state the basis. `FitToScreen` -> `tray.scale.fit`.
/// Marks `(Default)` when `scale == default` (`default_label`).
pub(super) fn bitmap_scale_label(scale: PreviewScale, default: PreviewScale) -> String {
    let label = match scale {
        PreviewScale::FitToScreenReduced(percent) | PreviewScale::Percent(percent) => {
            crate::lang::trf!("tray.percent", value => percent.to_string())
        }
        _ => crate::lang::tr!("tray.scale.fit"),
    };

    default_label(&label, scale == default)
}

/// Label for one `DOCUMENT_SCALE_CHOICES` share: `Percent(n)` -> `tray.percent` (`{n}%`),
/// anything else -> `tray.scale.fit` (`Fit to Screen`); `(Default)` when `scale == default`.
/// GOTCHA: the `_` arm also maps `FitToScreenReduced` to `Fit to Screen`; `DOCUMENT_SCALE_CHOICES`
/// never contains it (`AUDIO_SCALE_CHOICES` reuses this fn and is all `Percent`).
pub(super) fn document_scale_label(scale: PreviewScale, default: PreviewScale) -> String {
    let label = match scale {
        PreviewScale::Percent(percent) => {
            crate::lang::trf!("tray.percent", value => percent.to_string())
        }
        _ => crate::lang::tr!("tray.scale.fit"),
    };

    default_label(&label, scale == default)
}

/// Share at `index` in `DOCUMENT_SCALE_CHOICES`; `None` past the table (an id the menu never
/// offered). Click target of `Scaling -> Vector/Text/Ebook/Document/Font/Design/3D` via
/// `set_vector_scale`, `set_text_scale`, `set_ebook_scale`, `set_document_scale`,
/// `set_font_scale`, `set_design_scale`, `set_model_scale`
/// (`src/shell/tray/commands/setters.rs`).
pub(super) fn document_scale_at(index: u16) -> Option<PreviewScale> {
    DOCUMENT_SCALE_CHOICES.get(index as usize).copied()
}

/// Share at `index` in `AUDIO_SCALE_CHOICES`; `None` past the table. Click target of
/// `Scaling -> Audio` (`src/shell/tray/commands/setters.rs::set_audio_scale`).
pub(super) fn audio_scale_at(index: u16) -> Option<PreviewScale> {
    AUDIO_SCALE_CHOICES.get(index as usize).copied()
}

/// `Engine -> Video Engine` submenu: `Fallback` checkbox first, separator, then
/// `VIDEO_ENGINE_CHOICES` (`Best`, `MPV`, `FFmpeg`, `Native`, `Hybrid`).
///
/// CONTRACT: `Best`/`Native` flat rows are always enabled; `Hybrid` is greyed unless `ffplay`
/// is available (`src/config/config/setting_types.rs::VideoEngine::installed_in`).
/// `MPV`/`FFmpeg` always open path submenus and are never greyed (`append_video_path_menu`).
/// GOTCHA: `(Default)` is in the label (`DEFAULT_VIDEO_ENGINE = Best`); the radio bullet marks
/// `snap.video_engine` on flat rows only, while a popup engine bullets its active path row
/// inside its submenu. `Fallback` = `video_engine_fallback`, default `true`: a named engine
/// falls through to the others (`src/ui/preview_window/video_hw.rs::resolve_video_engine`).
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
            // MPV/FFmpeg are popups like the Office path engines: detected installs plus a
            // picker row, under the engine's own name (`append_video_path_menu`). Parent row is
            // plain (no radio bullet crosses submenu -> parent) and never greyed, so the picker
            // stays reachable when detection found nothing.
            VideoEngine::Mpv | VideoEngine::Ffmpeg => {
                append_video_path_menu(menu, snap, *engine);
            }
            _ => {
                // Flat row greyed when the engine is absent: `Best`/`Native` are always
                // present; `Hybrid` needs `ffplay`
                // (`src/config/config/setting_types.rs::VideoEngine::installed_in`).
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

    // Radio bullet at this level only for a flat `snap.video_engine`; when a popup engine is
    // in force every flat row is explicitly unchecked (its bullet lives on the active path row
    // inside its submenu). Marked one id at a time (`CheckMenuRadioItem(id, id, id)`): the flat
    // rows are not contiguous in `VIDEO_ENGINE_CHOICES` (MPV/FFmpeg sit between them).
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

/// Engine row label: the `VideoEngine` name, `(Default)` on `DEFAULT_VIDEO_ENGINE` (`Best`)
/// via `default_label`.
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

/// Popup submenu for one video engine with programs of its own (`Mpv` or `Ffmpeg` only; any
/// other engine returns with no submenu appended). Rows: detected installs, then picker; a
/// greyed `Not detected` row takes `base` when there are none.
///
/// MPV rows are `mpv.exe` paths (`src/formats/codecs.rs::mpv_installs`); FFmpeg rows are
/// `ffplay.exe` paths, one per folder (`src/formats/codecs.rs::ffmpeg_installs`). The FFmpeg
/// picker accepts any of `ffmpeg.exe`/`ffplay.exe`/`ffprobe.exe` and stores the folder's
/// `ffplay.exe` (`src/formats/codecs.rs::ffmpeg_installation_of`); incomplete folders are
/// rejected with a dialog.
///
/// CONTRACT: parent row is plain (no bullet, never greyed); when `snap.video_engine == engine`
/// the radio bullet goes on the in-use row from `video_path_items` (if any). Picking a detected
/// row or the picker sets `video_engine = engine` as well as the path
/// (`src/shell/tray/commands/setters.rs::{set_mpv_path, browse_mpv_path, set_ffmpeg_path,
/// browse_ffmpeg_path}`).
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

    // No installs -> greyed `Not detected` row at `base`, picker at `base + 1`
    // (`video_path_row_offset`). Picker rows are always `MF_STRING` (never greyed): pointing at
    // a program that exists is how an undetected engine gets one to run.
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

    // Only when this engine is in force: radio range over all item ids, marked on the row
    // `video_path_items` computed as in use (detected install, or picked path outside
    // detection). With no marked row nothing is checked.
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

/// Command offset of item `index` in an MPV/FFmpeg path submenu with `installs` detected
/// rows: `index` normally, `index + 1` when `installs == 0` (a greyed `Not detected` row takes
/// `base`). The picker is the last item (`index == installs`).
/// INVARIANT: `append_video_path_menu` assigns ids with this offset and the
/// `ID_TRAY_MPV_BASE`/`ID_TRAY_FFMPEG_PATH_BASE` arms in `src/shell/tray/event_loop.rs` decode
/// clicks the same way; both sides must re-enumerate the same install list
/// (`src/formats/codecs.rs::{mpv_installs, ffmpeg_installs}`).
pub(super) fn video_path_row_offset(installs: usize, index: usize) -> usize {
    index + usize::from(installs == 0)
}

/// Items of an MPV/FFmpeg path submenu: `(label, in_use)` per detected install in `installs`
/// order, then the picker. Picker label is `(…)` unless `chosen` is a path outside `installs`,
/// in which case it is `path_row_label(chosen, OFFICE_LABEL_BUDGET)`.
///
/// CONTRACT: `in_use` is true for each detected row whose path equals `in_use` (MPV installs
/// are not deduplicated, so a repeated path can mark more than one row); a detected install
/// marks its detected row even when `chosen` names that same install; a path matching no
/// install marks only the picker. With empty `installs` the picker is the only item (label
/// `(…)` unless `chosen` is non-empty).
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

/// `Engine -> Office Engine` submenu: every engine choice listed whether installed or not,
/// with `snap.office_engine` marked.
///
/// Rows: `MicrosoftOffice` flat row (`(Default)` from `DEFAULT_OFFICE_ENGINE`; greyed when none
/// of Word/Excel/PowerPoint is registered, `OfficeEngine::installed_in`); popups for
/// `LibreOffice` and `ONLYOFFICE` (`OFFICE_PATH_ENGINES` -> `append_office_path_menu`);
/// `ArtCraft` popup (`append_artcraft_menu`); separator; `Fallback` submenu
/// (`append_office_fallback_menu`).
///
/// GOTCHA: a Windows radio bullet cannot cross from a submenu to its parent row, so popup
/// engine parent rows carry no bullet. When a popup engine is in force the bullet sits inside
/// its submenu: on the active path row for LibreOffice/ONLYOFFICE
/// (`append_office_path_menu`), on the `Enabled` row for ArtCraft (`append_artcraft_menu`).
/// A popup engine not in force has no bullet on either path row.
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
    // Greyed when none of Word/Excel/PowerPoint is registered (`any_app_installed` via
    // `OfficeEngine::installed_in`, `src/formats/office_formats.rs`): a flat row has no picker
    // to fall back on. Popup engines grey individual rows instead and keep their pickers
    // enabled (`append_office_path_menu`, `append_artcraft_path_menu`).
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
        // Popup engine in force: no bullet on the flat row; the single bullet is inside the
        // popup — active path row (`append_office_path_menu`) or ArtCraft's `Enabled` row.
        let _ = unsafe {
            CheckMenuItem(
                office_menu,
                ID_TRAY_ENGINE_OFFICE_MS as u32,
                (MF_BYCOMMAND | MF_UNCHECKED).0,
            )
        };
    }

    // `office_fallback`: engine asked when the chosen engine cannot read the document at all
    // (`src/formats/office_formats.rs::engine_chain`); below a separator, after the engines.
    let _ = unsafe { AppendMenuW(office_menu, MF_SEPARATOR, 0, PCWSTR::null()) };
    append_office_fallback_menu(office_menu, snap);

    let _ = append_translated_submenu(
        parent,
        MF_STRING,
        office_menu_guard,
        &crate::lang::tr!("tray.office_engine"),
    );
}

/// `Engine -> Office Engine -> Fallback` submenu: engine asked when `office_engine` cannot
/// read a document at all (not when it reads and then fails to render). Lists
/// `OFFICE_FALLBACK_CHOICES`, radio-checked when `snap.office_fallback` is in the table.
///
/// `Best` walks installed engines in app order; a named choice adds only its engine
/// (`src/formats/office_formats.rs::engine_chain`; `ArtCraft` expands per family in
/// `for_document`). Listed below a separator in the parent because it is not an engine choice.
fn append_office_fallback_menu(parent: HMENU, snap: &AppConfig) {
    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    for (index, fallback) in OFFICE_FALLBACK_CHOICES.iter().enumerate() {
        // Named fallback whose engine is not installed is greyed (`OfficeFallback::engine` ->
        // `installed_in`); `Best` (`engine() == None`) is never greyed. Same availability
        // grey-out as `append_video_engine_menu`'s flat rows.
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

/// Fallback row label: `Best` -> translated `tray.best`; named choices ->
/// `OfficeFallback::label` (`src/config/config/setting_types.rs`), an untranslated product
/// name.
fn office_fallback_label(fallback: OfficeFallback) -> String {
    match fallback {
        OfficeFallback::Best => crate::lang::tr!("tray.best"),
        other => other.label().to_string(),
    }
}

/// Popup submenu for one Office engine with its own program (`LibreOffice` -> `soffice.exe`,
/// `OnlyOffice` -> `docbuilder.exe`; rows from `OFFICE_PATH_ENGINES`). Two rows: detected
/// program (offset 0) and picker/manual path (offset 1) — `OFFICE_PATH_ITEMS` per engine.
///
/// CONTRACT: parent row is plain (no bullet: radio bullets cannot cross submenu -> parent).
/// When `snap.office_engine == engine`, `CheckMenuRadioItem(base..=base + 1)` marks the manual
/// row if `manual` (config path trimmed, non-empty, `is_file()`), else the detected row — even
/// when that row is the greyed `Not detected` row. When this engine is not in force both rows
/// are explicitly unchecked.
///
/// Detected row is greyed when `detected_program()` found nothing; picker row is always
/// `MF_STRING`: it shows `tray.office_path.none` (`(…)`) while the config path is empty and
/// `path_row_label` otherwise. Picking either row sets `office_engine = engine` too, plus
/// `StopEngines` (`src/shell/tray/commands/setters.rs::set_office_engine_path`).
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

    // Picker row is marked only while the configured path is an existing file; a stale path
    // is not run, detection answers instead (`src/engines/libreoffice_render.rs::program_in`,
    // `src/engines/cli_office_render.rs::program_in`).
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

    // Manual/picker row is never greyed: pointing at an existing program gives an undetected
    // engine one to run (e.g. a portable copy outside detection's folders), and the picker
    // dialog uses `OFN_FILEMUSTEXIST`
    // (`src/shell/tray/commands/setters.rs::pick_program_file`), so the returned path exists.
    // Label is `(…)` while `*_path` is empty, else the shortened path (a stale path still shows,
    // but `manual` above stays false). Detected row is greyed when nothing was detected:
    // picking it would put an engine with no program in force; the next load/reload resets
    // that choice (`src/formats/office_formats.rs::reset_unavailable_choices`).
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

    // Bullet appears only when this engine is in force (its parent row cannot carry one):
    // manual row if `manual`, else detected row — `base` is marked even when it shows a
    // greyed `Not detected`. Another engine's submenu stays bulletless.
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

/// `Engine -> Office Engine -> ArtCraft` popup: `Enabled` row (`ID_TRAY_ARTCRAFT_ENABLED`)
/// selecting the trio as Office engine, separator, then each `ART_CRAFT_ENGINES` member's
/// two path rows (`append_artcraft_path_menu`).
///
/// CONTRACT: `Enabled` is checked (`CheckMenuItem` `MF_CHECKED`, a checkmark — Windows radio
/// bullets cannot cross into a submenu) exactly while `snap.office_engine == ArtCraft`;
/// clicking it runs `set_office_engine(ArtCraft)` (`src/shell/tray/event_loop.rs`). It loses
/// the check only when another engine is chosen in the parent menu; there is no per-engine
/// on/off. Member rows only choose that member's program (`set_artcraft_engine_path` never
/// changes `office_engine`).
///
/// `Enabled` is greyed when no member is installed (`OfficeEngine::ArtCraft.installed_in` =
/// any of `WordCraft`/`GridCraft`/`DeckCraft`). Member picker rows stay enabled regardless.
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

/// Popup path submenu for one `ART_CRAFT_ENGINES` member (`WordCraft`/`DeckCraft`/
/// `GridCraft`): detected program (offset 0) and picker/manual path (offset 1). Picking a row
/// sets only that member's path, never `office_engine` (`set_artcraft_engine_path`).
///
/// CONTRACT: unlike `append_office_path_menu`, the radio bullet here is not the in-force mark
/// (`Enabled` in `append_artcraft_menu` carries that): it marks the program in use — manual row
/// if `manual` (path exists), else detected row — whether or not the trio is in force.
/// GOTCHA: when neither exists (`!manual && detected.is_none()`) no row is marked and the
/// detected row is the greyed `Not detected`; an engine path menu in force still marks its
/// greyed base row instead.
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

/// Char budget for path row labels (`path_row_label`), shared by Office and video path rows.
/// UNIT: Unicode scalar values (`chars().count()`); a single final path component longer than
/// `budget - 2` is still kept whole, so the result can exceed this.
pub(super) const OFFICE_LABEL_BUDGET: usize = 52;

/// `Engine -> Away Timer` submenu: writes `afk_timer_seconds` (`UNIT: seconds`,
/// `DEFAULT_AFK_TIMER_SECS = 60`) from `AFK_TIMER_CHOICES_SECS` (longest first:
/// 3600, 1800, 600, 300, 60, 30, 15; ids `ID_TRAY_AFK_TIMER_BASE + index`).
///
/// One setting shared by every `EngineIdle::Away` (`Until Away`, last item of each `… TTL`
/// submenu below) and the away cache flush (`respect_away_timer`): an `Away` engine is let go
/// when the run has had no hover/preview/pin activity for this long OR its own idle reaches
/// this long (`src/app/afk.rs::{the_run_is_away, engine_is_idle}`).
/// GOTCHA: a hand-edited value not in the table leaves nothing marked rather than being
/// rounded; ids only cover table entries (`afk_timer_secs_at` is `None` past the end).
pub(super) fn append_afk_timer_menu(parent: HMENU, snap: &AppConfig) {
    let seconds = snap.afk_timer_seconds;

    let Some(menu_guard) = MenuGuard::new() else {
        return;
    };
    let menu = menu_guard.handle();

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers
    // the `PCWSTR`s borrow and stays alive until the loop ends.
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

/// One `… Engine TTL` submenu builder (`Office Engine TTL`, `WebView2 TTL`, `WebView2 PDF TTL`,
/// `MPV TTL`, `F3D TTL`; `src/shell/tray/menus.rs`): lists `ENGINE_IDLE_CHOICES` with ids
/// `base + index`, radio-marks `idle` when it is in the table and nothing otherwise (a
/// hand-edited `config.ini` value).
///
/// `EngineIdle` meaning (`src/config/config/setting_types.rs`):
/// - `Away` (`Until Away (Default)`): expires on either clock — run away (no hover/preview/pin
///   activity for `afk_timer_seconds`) OR engine idle >= that timer
///   (`src/app/afk.rs::engine_is_idle`).
/// - `Seconds(n)`: `idle_for >= n`, independent of the away clock; `Seconds(0)` (`Never (0
///   seconds)`) expires as soon as a page has been drawn.
/// - `Indefinite`: never expires.
///
/// `enabled == false` greys the whole submenu (engine not installed); callers pass engine
/// availability (Office Engine TTL always passes `true`).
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

    // `AppendMenuW` copies its text during the call; `labels` owns the UTF-16 buffers
    // the `PCWSTR`s borrow and stays alive until the loop ends.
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

/// `Components` submenu: what this machine has for previews, grouped `Videos`, `Audio`,
/// `Images`, `Engines` (`append_codec_group`), plus `Install` (`append_install_menu`) when
/// `src/formats/codecs.rs::winget` finds `winget.exe`.
///
/// Row states (`append_codec_row` / `codec_row_label`): present -> `✔ name`, normal-looking,
/// id 0 (inert; picking it hits the `_ => {}` arm in `src/shell/tray/event_loop.rs`); missing
/// with `Row::link` -> `✖ name…`, normal-looking, id `base + index`, click asks then opens the
/// page (`open_codec_page` -> `src/shell/tray/commands/setters.rs::open_link`); missing with
/// no link -> `✖ name`, greyed, id 0.
///
/// GOTCHA: Windows cannot make an item normal-looking and unpickable, hence the id-0 rows and
/// the glyph marks instead of menu checkmarks (a greyed item's checkmark is drawn greyed too).
/// The `Install` submenu runs a `winget` install on a worker thread and opens no page.
pub(super) fn append_codecs_menu(menu: HMENU, _snap: &AppConfig) {
    let Some(codecs_menu_guard) = MenuGuard::new() else {
        return;
    };
    let codecs_menu = codecs_menu_guard.handle();

    let video = codecs::video();
    let images = codecs::images();
    let audio = codecs::audio();

    // One `ID_TRAY_CODEC_BASE + offset` id run over the groups in listing order: Videos, Audio,
    // Images, Engines. `codec_row` rebuilds the same concatenation in the same order on click,
    // so an id maps to the row at that offset. INVARIANT: sum of the four group lengths <=
    // `CODEC_COMMANDS` (64), or ids spill into the next range (`src/shell/tray/ids.rs`).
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

    // Install submenu only when `codecs::winget()` (`src/formats/codecs.rs`) finds winget.exe;
    // otherwise Components stays link-only. `append_install_menu` itself appends nothing when
    // every installable row is already available.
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

/// `Components -> Install` submenu: one row per `codecs::installable()` entry that is missing
/// (`!row.available && row.winget.is_some()`), labelled by `install_row`.
///
/// INVARIANT: id is `ID_TRAY_INSTALL_BASE + index` into the fixed `installable()` table
/// (`src/formats/codecs.rs::installable`), not into the filtered visible rows — the same engine
/// keeps the same id after an install removes its row (`install_engine` re-reads by index).
/// While `winget::in_flight()` is `Some(package)`, all rows are unpickable (id 0) and that
/// row's label says installing (`src/app/winget.rs::{in_flight, install}`); one install at a
/// time is the whole guard. No listed rows -> no submenu appended.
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

/// Label and pickability of one `Components -> Install` row.
/// CONTRACT: `package` is `Row::winget` (winget package id); `in_flight` is
/// `src/app/winget.rs::in_flight()` (package id of the running install).
/// `Some(busy) if busy == package` -> `tray.installing` label, unpickable; any other `Some` ->
/// plain name, unpickable; `None` -> plain name, pickable. Pure, so pickability is tested
/// without a menu (`src/shell/tray/tests.rs`).
pub(super) fn install_row(name: &str, package: &str, in_flight: Option<&str>) -> (String, bool) {
    match in_flight {
        Some(busy) if busy == package => {
            (crate::lang::trf!("tray.installing", name => name), false)
        }
        Some(_) => (name.to_string(), false),
        None => (name.to_string(), true),
    }
}

/// Click on a `Components -> Install` row: `index` is `cmd - ID_TRAY_INSTALL_BASE` into
/// `codecs::installable()`. No-op when the index is out of range, the row has no `winget` id,
/// is already `available`, or an install is in flight. Otherwise asks
/// `dialogs::confirm_install(name, id)` (`src/app/dialogs.rs`) and on yes calls
/// `winget::install(&row)` (`src/app/winget.rs`).
///
/// Row is re-read from the live table rather than kept from the menu build (same for
/// `open_codec_page`), so an engine installed in the meantime is never installed over again.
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

/// One `Components` group submenu (translated title, then one row per `Row` via
/// `append_codec_row`). `base` is the group's first command id in the single codec id run
/// (`append_codecs_menu`).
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

/// One `Components` row. `pickable = !row.available && row.link.is_some()`; id is
/// `base + index` only when pickable, else 0.
/// - present: `MF_STRING`, id 0 — normal-looking but inert (click reports command 0, ignored);
/// - missing with link: `MF_STRING`, id `base + index` — normal-looking and pickable;
/// - missing without link: `MF_STRING | MF_GRAYED`, id 0 — visibly disabled.
///
/// Label glyphs come from `codec_row_label`.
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

/// Display label for a path row (Office/video path rows): returns `path` unchanged while it is
/// at most `budget` chars (`chars().count()`), else `…\` plus as many whole trailing path
/// components as fit in `budget` chars (`…` and its separator take 2).
/// GOTCHA: the last component alone is always kept even if it exceeds `budget`, so the result
/// can be longer than `budget`; separators are normalized to `\` in the shortened form.
pub(super) fn path_row_label(path: &Path, budget: usize) -> String {
    let shown = path.to_string_lossy();

    if shown.chars().count() <= budget {
        return shown.into_owned();
    }

    // `…` + `\` take 2 chars of the budget; the rest is the tail's char count.
    let room = budget.saturating_sub(2);
    let mut kept: Vec<&str> = Vec::new();
    let mut width = 0;

    for part in shown.split(['\\', '/']).rev() {
        // +1 for the `\` joining this component to the one already kept (none for the first).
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

/// Label of one `Components` row: `✔ name` (available), `✖ name…` (missing with a link:
/// pickable, trailing `…` = a dialog follows — `dialogs::confirm_open_page`), `✖ name`
/// (missing without a link: greyed).
///
/// WHY glyphs instead of the `MF_CHECKED` checkmark column: Windows draws a disabled item's
/// checkmark greyed along with the row, so one glyph vocabulary (`✔`/`✖`) reads the same on
/// normal and greyed rows.
fn codec_row_label(row: &Row) -> String {
    if row.available {
        format!("\u{2714} {}", row.name)
    } else if row.link.is_some() {
        format!("\u{2716} {}\u{2026}", row.name)
    } else {
        format!("\u{2716} {}", row.name)
    }
}

/// Click on a `Components` row: `index` is `cmd - ID_TRAY_CODEC_BASE` into `codec_row`'s
/// concatenated groups (Videos, Audio, Images, Engines). No-op when the row is now available
/// or has no `Row::link`; otherwise asks `dialogs::confirm_open_page(name, url)`
/// (`src/app/dialogs.rs`) and on yes calls `open_link`
/// (`src/shell/tray/commands/setters.rs`, opens in the user's own browser).
///
/// Row is re-read from the machine, not kept from the menu build, so an id still names the
/// row at that position now. The link is taken from the fresh row too: a format like
/// `HEIF (HEIC)` has two possible packages and `Row::link` holds whichever is missing now
/// (`src/formats/codecs.rs::images`).
pub(super) fn open_codec_page(index: u16) {
    let Some(row) = codec_row(index as usize) else {
        return;
    };

    // Answer from the live row, not the menu snapshot: a row now available (e.g. installed
    // while the menu was open) returns without a dialog, like a present row.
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

/// Row at `index` in the `Components` concatenation: `codecs::video()`, `audio()`, `images()`,
/// `engines()` in that order (matches `append_codecs_menu` id bases and `open_codec_page`).
fn codec_row(index: usize) -> Option<Row> {
    let mut rows = codecs::video();
    rows.extend(codecs::audio());
    rows.extend(codecs::images());
    rows.extend(codecs::engines());

    rows.into_iter().nth(index)
}

/// Label of one `ENGINE_IDLE_CHOICES` entry: `Away` -> `tray.engine_idle.away` — the
/// `(Default)` suffix is baked into that translated string, not added via `default_label`
/// (all five TTL settings default to `EngineIdle::Away`); `Indefinite` -> `Indefinitely`;
/// `Seconds(0)` -> `Never (0 seconds)`; `Seconds(n)` -> `duration_label(n)` (3600 = `1 hour`,
/// 30 = `30 seconds`, others minutes). Only `Seconds(30)` is a non-whole-minute value;
/// `Seconds(0)` is the special-cased "never"; 3600 is the only one rendered in hours.
pub(super) fn engine_idle_label(idle: EngineIdle) -> String {
    match idle {
        EngineIdle::Away => crate::lang::tr!("tray.engine_idle.away"),
        EngineIdle::Indefinite => crate::lang::tr!("tray.engine_idle.indefinite"),
        EngineIdle::Seconds(0) => crate::lang::tr!("tray.engine_idle.never"),
        EngineIdle::Seconds(seconds) => duration_label(seconds),
    }
}

/// `ENGINE_IDLE_CHOICES` entry at `index` (`cmd - ID_TRAY_*_IDLE_BASE`); `None` past the
/// table, so an id the menu never offered sets nothing.
pub(super) fn engine_idle_at(index: u16) -> Option<EngineIdle> {
    ENGINE_IDLE_CHOICES.get(index as usize).copied()
}

/// Label of one `AFK_TIMER_CHOICES_SECS` value: `duration_label(seconds)`, with `(Default)`
/// when `seconds == DEFAULT_AFK_TIMER_SECS` (60 -> `1 minute (Default)`). Of the seven
/// choices, only 30 s and 15 s are not whole minutes and read in seconds; 3600 reads
/// `1 hour`.
fn afk_timer_label(seconds: u64) -> String {
    let label = duration_label(seconds);

    default_label(&label, seconds == DEFAULT_AFK_TIMER_SECS)
}

/// Duration as menus write it. CONTRACT: exact `3600` -> `tray.duration.one_hour` (`1 hour`);
/// exact `60` -> `tray.duration.one_minute` (`1 minute`); `< 60` -> `tray.duration.seconds`
/// (`{n} seconds`); anything else -> `tray.duration.minutes` with `seconds / 60` (truncating:
/// `7200` -> `120 minutes`, not hours). Separate templates per shape so a language can reorder
/// number and unit.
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

/// `AFK_TIMER_CHOICES_SECS` value at `index` (`cmd - ID_TRAY_AFK_TIMER_BASE`); `None` past
/// the table.
pub(super) fn afk_timer_secs_at(index: u16) -> Option<u64> {
    AFK_TIMER_CHOICES_SECS.get(index as usize).copied()
}
