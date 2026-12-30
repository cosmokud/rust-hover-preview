use super::*;
use crate::config::config::{
    OfficeEngine, DEFAULT_IMAGE_CACHE_MB, DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN,
};
use crate::shell::tray::ids::{
    ID_TRAY_BYPASS_PLACEMENT, ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
    ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN, ID_TRAY_WEBVIEW_PDF_IDLE_BASE,
};
use std::path::PathBuf;

/// `ENGINE_IDLE_CHOICES` through `engine_idle_label` = the nine rows every `… TTL` submenu
/// (`submenus::append_engine_idle_menu`) offers, longest first: `Indefinitely`, `1 hour` ..
/// `30 seconds`, `Never (0 seconds)`, `Until Away (Default)`.
/// CONTRACT: last choice == `AppConfig::default().office_engine_idle` (`EngineIdle::Away`);
/// the `(Default)` suffix is baked into `lang/en-US.json` (`tray.engine_idle.away`), not
/// applied by `submenus::default_label`.
#[test]
fn engine_idle_is_offered_longest_first_and_away_last() {
    assert_eq!(
        ENGINE_IDLE_CHOICES.map(engine_idle_label),
        [
            "Indefinitely".to_string(),
            "1 hour".to_string(),
            "30 minutes".to_string(),
            "10 minutes".to_string(),
            "5 minutes".to_string(),
            "1 minute".to_string(),
            "30 seconds".to_string(),
            "Never (0 seconds)".to_string(),
            "Until Away (Default)".to_string(),
        ]
    );

    assert_eq!(
        ENGINE_IDLE_CHOICES[ENGINE_IDLE_CHOICES.len() - 1],
        crate::config::config::AppConfig::default().office_engine_idle,
        "the item the app starts at is the last one"
    );
}

/// `ENGINE_IDLE_CHOICES[..8]` ranks strictly decreasing (`Indefinite` -> `u64::MAX`,
/// `Seconds(n)` -> `n`): `Never (0 seconds)` at index 7, `Away` last at index 8.
#[test]
fn engine_idle_times_are_listed_longest_first() {
    fn rank(idle: EngineIdle) -> u64 {
        match idle {
            EngineIdle::Indefinite => u64::MAX,
            EngineIdle::Away => 0,
            EngineIdle::Seconds(seconds) => seconds,
        }
    }

    assert!(
        ENGINE_IDLE_CHOICES[..8]
            .windows(2)
            .all(|pair| rank(pair[0]) > rank(pair[1])),
        "every time is shorter than the one above it: {ENGINE_IDLE_CHOICES:?}"
    );
    assert_eq!(ENGINE_IDLE_CHOICES[7], EngineIdle::Seconds(0));
    assert_eq!(ENGINE_IDLE_CHOICES[8], EngineIdle::Away);
}

/// `submenus::append_engine_idle_menu` over each of the five `ID_TRAY_*_IDLE_BASE`: one row
/// per `ENGINE_IDLE_CHOICES` entry in table order, `MFS_CHECKED` only on the row equal to the
/// held `EngineIdle`; `enabled = false` sets `MFS_GRAYED` on the submenu row.
#[test]
fn every_ttl_submenu_offers_nine_radios_with_the_setting_marked() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuState, GetMenuStringW, GetSubMenu,
        MFS_CHECKED, MFS_GRAYED, MF_BYPOSITION,
    };

    use submenus::append_engine_idle_menu;

    // ORDER: one menu build per `ID_TRAY_*_IDLE_BASE` (MPV, Office, WebView2, WebView2 PDF,
    // F3D); all five share `append_engine_idle_menu` and differ only in base id.
    for base in [
        ID_TRAY_MPV_IDLE_BASE,
        ID_TRAY_ENGINE_IDLE_BASE,
        ID_TRAY_WEBVIEW_IDLE_BASE,
        ID_TRAY_WEBVIEW_PDF_IDLE_BASE,
        ID_TRAY_F3D_IDLE_BASE,
    ] {
        for (index, idle) in ENGINE_IDLE_CHOICES.iter().enumerate() {
            let parent = unsafe { CreatePopupMenu().unwrap() };
            append_engine_idle_menu(parent, "A TTL", base, *idle, true);

            let menu = unsafe { GetSubMenu(parent, 0) };
            assert_eq!(
                unsafe { GetMenuItemCount(menu) },
                ENGINE_IDLE_CHOICES.len() as i32,
                "the submenu offers one item per answer and nothing else"
            );

            for (position, choice) in ENGINE_IDLE_CHOICES.iter().enumerate() {
                let mut text = [0u16; 64];
                let written = unsafe {
                    GetMenuStringW(menu, position as u32, Some(&mut text), MF_BYPOSITION)
                };
                assert_eq!(
                    String::from_utf16_lossy(&text[..written as usize]),
                    engine_idle_label(*choice),
                    "the item at {position} is the answer it lists"
                );

                let state = unsafe { GetMenuState(menu, position as u32, MF_BYPOSITION) };
                assert_eq!(
                    state & MFS_CHECKED.0 != 0,
                    position == index,
                    "only the answer the setting holds is marked"
                );
            }

            let _ = unsafe { DestroyMenu(parent) };
        }

        // GOTCHA: `enabled = false` greys the submenu's own row on the parent.
        let parent = unsafe { CreatePopupMenu().unwrap() };
        append_engine_idle_menu(parent, "A TTL", base, EngineIdle::Away, false);

        let state = unsafe { GetMenuState(parent, 0, MF_BYPOSITION) };
        assert!(
            state & MFS_GRAYED.0 != 0,
            "a machine without the engine has nothing to keep",
        );

        let _ = unsafe { DestroyMenu(parent) };
    }
}

#[test]
fn a_pin_key_is_named_with_each_alternative_capitalized() {
    assert_eq!(pin_key_label("mouse3,space"), "Mouse3, Space");
    assert_eq!(pin_key_label("space"), "Space");
    assert_eq!(pin_key_label("f7"), "F7");
    assert_eq!(pin_key_label(""), "");
}

/// `pin_only_mode_label` = `Pin Mode Only (<keys>)` via `pin_key_alternatives`: comma-split
/// alternatives reordered keyboard-before-mouse (main key after the last `+` decides the
/// class) and capitalized by `pin_key_label`; no alternative (`""`, `"  , ,"`) -> plain
/// `Pin Mode Only`.
#[test]
fn the_pin_mode_only_row_names_the_pin_key() {
    assert_eq!(
        pin_only_mode_label("mouse3,space"),
        "Pin Mode Only (Space, Mouse3)"
    );
    assert_eq!(pin_only_mode_label("space"), "Pin Mode Only (Space)");
    assert_eq!(
        pin_only_mode_label("ctrl+space,mouse3"),
        "Pin Mode Only (Ctrl+space, Mouse3)"
    );
    assert_eq!(
        pin_only_mode_label("mouse4,page_down"),
        "Pin Mode Only (Page_down, Mouse4)"
    );
    assert_eq!(pin_only_mode_label(""), "Pin Mode Only");
    assert_eq!(pin_only_mode_label("  , ,"), "Pin Mode Only");
}

#[test]
fn the_preview_row_names_the_key_that_throws_it() {
    assert_eq!(enable_preview_label("f7"), "Enable Preview (F7)");
    assert_eq!(
        enable_preview_label("ctrl+alt+f8"),
        "Enable Preview (Ctrl+alt+f8)"
    );
}

/// `Background` submenu tables: each half lists its `*_BACKGROUND_CHOICES` in id order
/// (`background_label`), and positional `background_at` / `dds_background_at` /
/// `html_background_at` / `zoom_background_at` round-trip the table with `None` past the end.
/// Each half marks exactly one row — its own `DEFAULT_*_BACKGROUND` constant. Not every half
/// lists all four: DDS (texture) 2, HTML (page) 3, ZOOM 3, the rest 4.
#[test]
fn every_offered_background_is_one_the_setting_keeps() {
    assert_eq!(
        BACKGROUND_CHOICES.map(|choice| background_label(choice, DEFAULT_IMAGE_BACKGROUND)),
        [
            "Transparent".to_string(),
            "Black".to_string(),
            "White".to_string(),
            "Checkerboard (Default)".to_string(),
        ]
    );

    // Zoom half = `ZOOM_BACKGROUND_CHOICES` (Black, White, Checkerboard): the band beside a
    // picture zoomed past its window is painted chrome, not desktop showing through (layered
    // window hit-tests pixel shape, so Transparent would be click-through); its default is
    // `DEFAULT_ZOOM_BACKGROUND` = Black.
    assert_eq!(
        ZOOM_BACKGROUND_CHOICES.map(|choice| background_label(choice, DEFAULT_ZOOM_BACKGROUND)),
        [
            "Black (Default)".to_string(),
            "White".to_string(),
            "Checkerboard".to_string(),
        ]
    );

    // Each half marks exactly one row: the `DEFAULT_*_BACKGROUND` constant it starts at.
    for (choices, default) in [
        (&BACKGROUND_CHOICES[..], DEFAULT_IMAGE_BACKGROUND),
        (&BACKGROUND_CHOICES[..], DEFAULT_VECTOR_BACKGROUND),
        (&BACKGROUND_CHOICES[..], DEFAULT_FONT_BACKGROUND),
        (&BACKGROUND_CHOICES[..], DEFAULT_DESIGN_BACKGROUND),
        (&DDS_BACKGROUND_CHOICES[..], DEFAULT_DDS_BACKGROUND),
        (&HTML_BACKGROUND_CHOICES[..], DEFAULT_HTML_BACKGROUND),
        (&ZOOM_BACKGROUND_CHOICES[..], DEFAULT_ZOOM_BACKGROUND),
    ] {
        let marked: Vec<TransparentBackground> = choices
            .iter()
            .copied()
            .filter(|choice| background_label(*choice, default).ends_with(" (Default)"))
            .collect();

        assert_eq!(
            marked,
            [default],
            "the backdrop a half starts at is the one it marks"
        );
    }

    for (index, background) in BACKGROUND_CHOICES.iter().enumerate() {
        assert_eq!(background_at(index as u16), Some(*background));
    }

    assert_eq!(
        background_at(BACKGROUND_CHOICES.len() as u16),
        None,
        "an id past the last item is not one the menu offered"
    );

    // DDS (texture) half: own table `DDS_BACKGROUND_CHOICES` and base, 2 wide; same
    // round-trip through `dds_background_at`.
    for (index, background) in DDS_BACKGROUND_CHOICES.iter().enumerate() {
        assert_eq!(dds_background_at(index as u16), Some(*background));
    }

    assert_eq!(
        dds_background_at(DDS_BACKGROUND_CHOICES.len() as u16),
        None,
        "a backdrop the texture's half does not offer is not one of its items"
    );

    // HTML (page) half: `HTML_BACKGROUND_CHOICES`, own base, 3 wide; same round-trip
    // through `html_background_at`.
    for (index, background) in HTML_BACKGROUND_CHOICES.iter().enumerate() {
        assert_eq!(html_background_at(index as u16), Some(*background));
    }

    assert_eq!(
        html_background_at(HTML_BACKGROUND_CHOICES.len() as u16),
        None,
        "a backdrop a page's half does not offer is not one of its items"
    );

    // Zoom half: `ZOOM_BACKGROUND_CHOICES`, own base, 3 wide; same round-trip through
    // `zoom_background_at`.
    for (index, background) in ZOOM_BACKGROUND_CHOICES.iter().enumerate() {
        assert_eq!(zoom_background_at(index as u16), Some(*background));
    }

    assert_eq!(
        zoom_background_at(ZOOM_BACKGROUND_CHOICES.len() as u16),
        None,
        "a backdrop the zoom's half does not offer is not one of its items"
    );
}

/// INVARIANT: the seven `Background` half ranges `base..base + choices.len()` are pairwise
/// disjoint and contain none of the neighbouring ids listed below (theme, markdown,
/// open-config, image-shuffle, scale bases, type-images, trigger-enabled, render-html).
/// WHY: `tray_window_proc` matches range arms in order, so an id shared with a range is
/// dispatched as that submenu's item when the range arm comes first.
#[test]
fn the_seven_halves_of_the_background_submenu_carry_different_ids() {
    // Width = choices.len() per half (DDS 2, HTML 3, ZOOM 3, rest 4); the seven ranges must
    // stay disjoint.
    let halves = [
        (
            ID_TRAY_IMAGE_BACKGROUND_BASE,
            BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_FONT_BACKGROUND_BASE,
            BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_DDS_BACKGROUND_BASE,
            DDS_BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_DESIGN_BACKGROUND_BASE,
            BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_VECTOR_BACKGROUND_BASE,
            BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_HTML_BACKGROUND_BASE,
            HTML_BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_ZOOM_BACKGROUND_BASE,
            ZOOM_BACKGROUND_CHOICES.len() as u16,
        ),
    ];

    for (index, half) in halves.iter().enumerate() {
        for other in &halves[index + 1..] {
            let ours = half.0..half.0 + half.1;
            let theirs = other.0..other.0 + other.1;

            assert!(
                !ours.contains(&other.0) && !theirs.contains(&half.0),
                "the ranges {ours:?} and {theirs:?} overlap"
            );
        }
    }

    // Nearby single-row and base ids that must stay outside every half range: theme,
    // markdown, open-config, image-shuffle, `Scale`/`Video Scale` bases, type-images,
    // trigger-enabled, render-html.
    for elsewhere in [
        ID_TRAY_THEME_LIGHT,
        ID_TRAY_MARKDOWN_RENDERED,
        ID_TRAY_OPEN_CONFIG,
        ID_TRAY_IMAGE_SHUFFLE,
        ID_TRAY_SCALE_BASE,
        ID_TRAY_VIDEO_SCALE_BASE,
        ID_TRAY_TYPE_IMAGES,
        ID_TRAY_TRIGGER_ENABLED,
        ID_TRAY_RENDER_HTML,
    ] {
        for half in halves {
            let ours = half.0..half.0 + half.1;

            assert!(
                !ours.contains(&elsewhere),
                "the range {ours:?} contains {elsewhere}, which is another item's id"
            );
        }
    }
}

/// The `Pin Mode` rows are pairwise distinct ids and fall outside the submenu ranges a click
/// is read against first (`ID_TRAY_ENGINE_IDLE_BASE`, the `Image`/`HTML`/`Zoom` background
/// ranges, `ID_TRAY_SCALE_BASE` `BITMAP_SCALE_CHOICES.len()` wide). Also pins
/// `AppConfig::default()` for every pin setting the tray draws a tick from: each equals its
/// `DEFAULT_*` constant and the expected enum variant.
#[test]
fn the_pin_mode_rows_are_ids_of_their_own() {
    for (row, other) in [
        (ID_TRAY_PIN_UPDATE, ID_TRAY_PIN_UPDATE_HOVER),
        (ID_TRAY_PIN_UPDATE_TOP, ID_TRAY_PIN_UPDATE),
        (ID_TRAY_PIN_UPDATE_TOP, ID_TRAY_PIN_UPDATE_HOVER),
        (ID_TRAY_PIN_RESTORE, ID_TRAY_ENABLE),
        (ID_TRAY_PIN_RESTORE, ID_TRAY_PIN_UPDATE),
        (ID_TRAY_PIN_RESTORE, ID_TRAY_PIN_UPDATE_HOVER),
        (ID_TRAY_PIN_RESTORE, ID_TRAY_PIN_UPDATE_TOP),
        (
            ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW,
            ID_TRAY_PIN_ALWAYS_ON_TOP,
        ),
        (
            ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW,
            ID_TRAY_PIN_RESTORE,
        ),
        (
            ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW,
            ID_TRAY_PIN_UPDATE,
        ),
        (ID_TRAY_PIN_UPDATE, ID_TRAY_TRIGGER_ENABLED),
        (ID_TRAY_PIN_UPDATE_HOVER, ID_TRAY_TRIGGER_ENABLED),
        (ID_TRAY_PIN_NAV_IMAGE_ALL, ID_TRAY_PIN_NAV_IMAGE_CATEGORY),
        (ID_TRAY_PIN_NAV_VIDEO_ALL, ID_TRAY_PIN_NAV_VIDEO_CATEGORY),
        (ID_TRAY_PIN_NAV_AUDIO_ALL, ID_TRAY_PIN_NAV_AUDIO_CATEGORY),
        (ID_TRAY_PIN_NAV_OTHERS_ALL, ID_TRAY_PIN_NAV_OTHERS_CATEGORY),
        (ID_TRAY_PIN_NAV_IMAGE_ALL, ID_TRAY_PIN_NAV_VIDEO_ALL),
        (ID_TRAY_PIN_NAV_IMAGE_ALL, ID_TRAY_PIN_NAV_AUDIO_ALL),
        (ID_TRAY_PIN_NAV_IMAGE_ALL, ID_TRAY_PIN_NAV_OTHERS_ALL),
        (ID_TRAY_PIN_NAV_VIDEO_ALL, ID_TRAY_PIN_NAV_AUDIO_ALL),
        (ID_TRAY_PIN_NAV_VIDEO_ALL, ID_TRAY_PIN_NAV_OTHERS_ALL),
        (ID_TRAY_PIN_NAV_AUDIO_ALL, ID_TRAY_PIN_NAV_OTHERS_ALL),
        (ID_TRAY_PIN_NAV_VIDEO_ALL, ID_TRAY_PIN_UPDATE),
        (ID_TRAY_PIN_NAV_VIDEO_ALL, ID_TRAY_PIN_UPDATE_HOVER),
        (ID_TRAY_PIN_NAV_IMAGE_ALL, ID_TRAY_PIN_PAUSE_AUDIO),
        (ID_TRAY_PIN_NAV_VIDEO_ALL, ID_TRAY_PIN_PAUSE_AUDIO),
        (ID_TRAY_PIN_NAV_VIDEO_ALL, ID_TRAY_PIN_PAUSE_VIDEO),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_MINIMIZE_TASKBAR),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_UPDATE),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_UPDATE_HOVER),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_NAV_IMAGE_ALL),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_NAV_VIDEO_ALL),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_NAV_AUDIO_ALL),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_NAV_OTHERS_ALL),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_PAUSE_AUDIO),
        (ID_TRAY_PIN_MINIMIZE_BUBBLE, ID_TRAY_PIN_PAUSE_VIDEO),
        (ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_UPDATE),
        (ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_UPDATE_HOVER),
        (ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_NAV_IMAGE_ALL),
        (ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_NAV_VIDEO_ALL),
        (ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_NAV_AUDIO_ALL),
        (ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_NAV_OTHERS_ALL),
        (ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_PAUSE_AUDIO),
        (ID_TRAY_PIN_MINIMIZE_TASKBAR, ID_TRAY_PIN_PAUSE_VIDEO),
        (
            ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE,
            ID_TRAY_PIN_SHORTCUTS_PRIORITIZE,
        ),
        (
            ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE,
            ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU,
        ),
        (
            ID_TRAY_PIN_SHORTCUTS_PRIORITIZE,
            ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU,
        ),
        (ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE, ID_TRAY_PIN_UPDATE),
        (ID_TRAY_PIN_SHORTCUTS_PRIORITIZE, ID_TRAY_PIN_UPDATE),
        (
            ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY,
            ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE,
        ),
        (
            ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY,
            ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY,
        ),
        (
            ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY,
            ID_TRAY_PIN_SHORTCUTS_PRIORITIZE,
        ),
        (
            ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY,
            ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP,
        ),
    ] {
        assert_ne!(row, other, "two rows of the menu share the id {row}");
    }

    // The pin nav/minimize/always-on-top rows must stay outside these submenu ranges
    // (engine-idle, image/html/zoom backgrounds, bitmap scale): an id inside one is
    // dispatched as that submenu's item instead of the row.
    for (base, len) in [
        (ID_TRAY_ENGINE_IDLE_BASE, ENGINE_IDLE_CHOICES.len() as u16),
        (
            ID_TRAY_IMAGE_BACKGROUND_BASE,
            BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_HTML_BACKGROUND_BASE,
            HTML_BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_ZOOM_BACKGROUND_BASE,
            ZOOM_BACKGROUND_CHOICES.len() as u16,
        ),
        (ID_TRAY_SCALE_BASE, BITMAP_SCALE_CHOICES.len() as u16),
    ] {
        for row in [
            ID_TRAY_PIN_NAV_IMAGE_ALL,
            ID_TRAY_PIN_NAV_IMAGE_CATEGORY,
            ID_TRAY_PIN_NAV_VIDEO_ALL,
            ID_TRAY_PIN_NAV_VIDEO_CATEGORY,
            ID_TRAY_PIN_NAV_AUDIO_ALL,
            ID_TRAY_PIN_NAV_AUDIO_CATEGORY,
            ID_TRAY_PIN_NAV_OTHERS_ALL,
            ID_TRAY_PIN_NAV_OTHERS_CATEGORY,
            ID_TRAY_PIN_MINIMIZE_BUBBLE,
            ID_TRAY_PIN_MINIMIZE_TASKBAR,
            ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW,
        ] {
            assert!(
                !(base..base + len).contains(&row),
                "the {row} row is inside the {base} range, so a click on it is read as that \
                 submenu's"
            );
        }
    }

    let defaults = crate::config::config::AppConfig::default();

    assert!(
        defaults.pin_update_enabled,
        "a pin follows what the user picks unless it is switched off"
    );
    assert!(
        !defaults.pin_update_on_hover,
        "the pointer's own hover is not one of the ways until it is asked for"
    );
    assert!(
        defaults.pin_update_move_to_top,
        "an update brings the pin to the top unless it is switched off"
    );
    assert_eq!(
        defaults.pin_nav_image, DEFAULT_PIN_NAV_IMAGE,
        "a walk anchored on a picture walks pictures only"
    );
    assert_eq!(
        defaults.pin_nav_video, DEFAULT_PIN_NAV_VIDEO,
        "a walk anchored on a video walks videos only"
    );
    assert_eq!(
        defaults.pin_nav_audio, DEFAULT_PIN_NAV_AUDIO,
        "a walk anchored on a sound walks sounds only"
    );
    assert_eq!(
        defaults.pin_nav_others, DEFAULT_PIN_NAV_OTHERS,
        "a walk anchored elsewhere walks the whole folder"
    );
    assert_eq!(
        defaults.pin_ctrl_right_click_menu,
        crate::config::config::DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU,
        "a right-click is the menu until the `QoL` switch moves it to `Ctrl`+right-click"
    );
    assert_eq!(
        defaults.pin_open_key,
        crate::config::config::DEFAULT_PIN_OPEN_KEY,
        "`Enter` opens the focused pin's file until `pin_open_key` is rebound in the file"
    );
    assert_eq!(
        defaults.pin_shortcuts_mode,
        crate::config::config::DEFAULT_PIN_SHORTCUTS_MODE,
        "the pin shortcut's mode starts where the setting's own default says"
    );
    assert_eq!(defaults.pin_shortcuts_mode, PinShortcutsMode::InFocusOnly);
    assert_eq!(
        defaults.pin_shortcuts_mode_in_force(),
        PinShortcutsMode::InFocusOnly,
        "`In-Focus Only` is the mode in force where the app starts"
    );
    assert_eq!(
        defaults.pin_shortcuts_global_mode,
        crate::config::config::DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE,
        "`Global Mode` starts where the setting's own default says"
    );
    assert!(
        !defaults.pin_shortcuts_global_mode,
        "`Global Mode` starts off: the pin key reaches an unfocused pin only when the pin itself holds the keyboard"
    );
    assert_eq!(
        defaults.pin_shortcuts_explorer_only,
        crate::config::config::DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY,
        "`Explorer Only` starts where its own default says"
    );
    assert!(
        !defaults.pin_shortcuts_explorer_only,
        "and `Explorer Only` starts off, now that `In-Focus Only` is the default mode"
    );
    assert_eq!(
        defaults.pin_shortcuts_prioritize,
        crate::config::config::DEFAULT_PIN_SHORTCUTS_PRIORITIZE,
        "a file's own Space shortcut stays in charge until `Prioritize Shortcuts` turns it over"
    );
    assert!(
        !defaults.pin_shortcuts_prioritize,
        "and `Prioritize Shortcuts` starts off"
    );
    assert_eq!(
        defaults.pin_shortcuts_global_mode_affect_always_on_top,
        crate::config::config::DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP,
        "`Global Mode`'s always-on-top row starts where its default says"
    );
    assert!(
        defaults.pin_shortcuts_global_mode_affect_always_on_top,
        "and `Affect Always On Top` starts on: an always-on-top pin is answered from anywhere, like any other pin"
    );
    assert_eq!(
        defaults.pin_always_on_top,
        crate::config::config::DEFAULT_PIN_ALWAYS_ON_TOP,
        "a fresh pin is always on top, where its own default says"
    );
    assert!(defaults.pin_always_on_top, "and `Enable` starts on");
    assert_eq!(
        defaults.pin_always_on_top_affect_detached_window,
        crate::config::config::DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW,
        "`Shared Across Windows` starts where its own default says"
    );
    assert!(
        !defaults.pin_always_on_top_affect_detached_window,
        "and it starts off: a detached window keeps the answer it was detached with"
    );
    assert_eq!(
        defaults.pin_out_of_focus,
        crate::config::config::DEFAULT_PIN_OUT_OF_FOCUS,
        "a fresh pin does nothing when it loses focus until `Out of Focus` says otherwise"
    );
    assert_eq!(
        defaults.pin_out_of_focus,
        PinOutOfFocus::Nothing,
        "and `Nothing` is the answer it starts at"
    );
    assert_eq!(
        defaults.pin_out_of_focus_affect_always_on_top,
        crate::config::config::DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP,
        "`Out of Focus`'s always-on-top row starts where its default says"
    );
    assert!(
        !defaults.pin_out_of_focus_affect_always_on_top,
        "and `Affect Always On Top` starts off: an always-on-top pin is left standing out of focus"
    );
    assert_eq!(
        defaults.pin_minimize_to, DEFAULT_PIN_MINIMIZE_TO,
        "a pin put away goes to the bubble on the desktop until it is told otherwise"
    );
}

/// `pin_mode_audio_playlist_always_open` defaults to
/// `DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN` (`false`), so a pinned sound card opens no
/// playlist band until asked. `ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN` and
/// `ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS` are the two distinct rows of
/// `Audio → Pin Mode → Playlist` (`submenus::append_playlist_menu`).
#[test]
fn the_playlist_rows_carry_an_id_apiece_and_always_open_starts_off() {
    let defaults = crate::config::config::AppConfig::default();

    assert_eq!(
        defaults.pin_mode_audio_playlist_always_open, DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN,
        "the app starts where the row's own default says"
    );
    assert!(
        !defaults.pin_mode_audio_playlist_always_open,
        "and it starts off: a sound pinned with no press on its card is a card and no band"
    );
    assert_ne!(
        ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN, ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS,
        "the two rows of the `Playlist` submenu are ids of their own"
    );
}

/// `pin_minimize_label` (`submenus::pin_minimize_label`): `Bubble` -> `To Bubble (Default)`
/// (`DEFAULT_PIN_MINIMIZE_TO`), `Taskbar` -> `To Taskbar`.
#[test]
fn the_minimize_rows_say_where_a_pin_goes() {
    assert_eq!(
        pin_minimize_label(PinMinimizeTo::Bubble),
        "To Bubble (Default)"
    );
    assert_eq!(pin_minimize_label(PinMinimizeTo::Taskbar), "To Taskbar");
}

/// `Pin Mode → Out of Focus` starts at `DEFAULT_PIN_OUT_OF_FOCUS` (`Nothing`, labelled
/// `Nothing (Default)`; `Close` unmarked). Also pins the `Shortcuts` mode rows: labels
/// `Global Mode`, `Explorer Only`, `In-Focus Only (Default)` (`DEFAULT_PIN_SHORTCUTS_MODE`),
/// `tray.affect_always_on_top` == `Affect Always On Top`, and distinct ids across the
/// out-of-focus and shortcuts rows.
#[test]
fn the_out_of_focus_rows_say_what_a_pin_does_and_mark_nothing_as_default() {
    let defaults = crate::config::config::AppConfig::default();
    assert_eq!(defaults.pin_out_of_focus, DEFAULT_PIN_OUT_OF_FOCUS);
    assert_eq!(defaults.pin_out_of_focus, PinOutOfFocus::Nothing);
    assert_eq!(
        pin_out_of_focus_label(PinOutOfFocus::Nothing),
        "Nothing (Default)"
    );
    assert_eq!(pin_out_of_focus_label(PinOutOfFocus::Close), "Close");
    assert_ne!(
        ID_TRAY_PIN_OUT_OF_FOCUS_NOTHING,
        ID_TRAY_PIN_OUT_OF_FOCUS_CLOSE
    );
    assert_ne!(
        ID_TRAY_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP,
        ID_TRAY_PIN_OUT_OF_FOCUS_CLOSE
    );
    assert_eq!(
        crate::lang::tr!("tray.affect_always_on_top"),
        "Affect Always On Top"
    );
    assert_ne!(
        ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE,
        ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP
    );
    assert_ne!(
        ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP,
        ID_TRAY_PIN_SHORTCUTS_PRIORITIZE
    );
    assert_ne!(
        ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE,
        ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY
    );
    assert_ne!(
        ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY,
        ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP
    );
    assert_ne!(
        ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY,
        ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY
    );
    assert_ne!(
        ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY,
        ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP
    );
    assert_eq!(pin_shortcuts_global_mode_label(), "Global Mode");
    assert_eq!(pin_shortcuts_explorer_only_label(), "Explorer Only");
    assert_eq!(
        pin_shortcuts_in_focus_only_label(),
        "In-Focus Only (Default)"
    );
    assert_eq!(
        pin_shortcuts_mode_label(PinShortcutsMode::Global),
        "Global Mode"
    );
    assert_eq!(
        pin_shortcuts_mode_label(PinShortcutsMode::ExplorerOnly),
        "Explorer Only"
    );
    assert_eq!(
        pin_shortcuts_mode_label(PinShortcutsMode::InFocusOnly),
        "In-Focus Only (Default)"
    );
}

/// `pin_shortcuts_menu_label` = `Shortcuts (<keys>)` via `pin_key_alternatives` (keyboard
/// alternatives before mouse, main key after the last `+` decides); no alternative -> plain
/// `Shortcuts`.
#[test]
fn the_shortcuts_row_names_the_pin_key() {
    assert_eq!(
        pin_shortcuts_menu_label("mouse3,space"),
        "Shortcuts (Space, Mouse3)"
    );
    assert_eq!(pin_shortcuts_menu_label("space"), "Shortcuts (Space)");
    assert_eq!(
        pin_shortcuts_menu_label("ctrl+space,mouse3"),
        "Shortcuts (Ctrl+space, Mouse3)"
    );
    assert_eq!(
        pin_shortcuts_menu_label("mouse4,page_down"),
        "Shortcuts (Page_down, Mouse4)"
    );
    assert_eq!(pin_shortcuts_menu_label(""), "Shortcuts");
    assert_eq!(pin_shortcuts_menu_label("  , ,"), "Shortcuts");
}

#[test]
fn the_pin_scaling_rows_have_expected_labels_default_and_ids() {
    let defaults = crate::config::config::AppConfig::default();
    assert_eq!(defaults.pin_scaling_mode, DEFAULT_PIN_SCALING_MODE);
    assert_eq!(defaults.pin_scaling_mode, PinScalingMode::UntilResized);
    assert_eq!(
        pin_scaling_label(PinScalingMode::UntilResized),
        "Until Resized (Default)"
    );
    assert_eq!(
        pin_scaling_label(PinScalingMode::UseScalingSettings),
        "Use Scaling Settings"
    );
    assert_ne!(
        ID_TRAY_PIN_SCALING_UNTIL_RESIZED,
        ID_TRAY_PIN_SCALING_USE_SETTINGS
    );
}

/// `trigger_key_affect_pin_mode` defaults to `DEFAULT_TRIGGER_KEY_AFFECT_PIN_MODE` (`false`):
/// the trigger key leaves a standing pin alone until asked. `ID_TRAY_TRIGGER_AFFECT_PIN` is
/// distinct from `ID_TRAY_TRIGGER_ENABLED` / `_DISABLE` / `_ENABLE`.
#[test]
fn the_trigger_keys_pin_row_starts_off_and_is_an_id_of_its_own() {
    let defaults = crate::config::config::AppConfig::default();

    assert_eq!(
        defaults.trigger_key_affect_pin_mode, DEFAULT_TRIGGER_KEY_AFFECT_PIN_MODE,
        "a fresh pin is not the trigger key's to take down"
    );

    for row in [
        ID_TRAY_TRIGGER_ENABLED,
        ID_TRAY_TRIGGER_DISABLE,
        ID_TRAY_TRIGGER_ENABLE,
    ] {
        assert_ne!(
            ID_TRAY_TRIGGER_AFFECT_PIN, row,
            "the trigger key's own rows share the id {row}"
        );
    }
}

/// The two `Volume` halves (`ID_TRAY_VIDEO_VOLUME_BASE`, `ID_TRAY_AUDIO_VOLUME_BASE`) are
/// `VOLUME_CHOICES.len()` wide (`[0, 1, 5, 10, 20, 35, 50, 65, 80, 100]` percent) and
/// disjoint. INVARIANT: table ascending `0`..=`100`; every `DEFAULT_VIDEO_VOLUME` /
/// `DEFAULT_AUDIO_VOLUME` in the table; both ranges exclude `ID_TRAY_TYPE_AUDIO` and the
/// `ID_TRAY_AUDIO_SEEK_BASE` range. `src/shell/tray/menus.rs` appends the rows reversed
/// (loudest first) while ids keep this ascending index.
#[test]
fn the_two_volume_submenus_carry_a_range_apiece() {
    let bases = [ID_TRAY_VIDEO_VOLUME_BASE, ID_TRAY_AUDIO_VOLUME_BASE];
    let width = VOLUME_CHOICES.len() as u16;

    assert_eq!(VOLUME_CHOICES[0], 0, "the topmost item is silence");
    assert_eq!(
        *VOLUME_CHOICES.last().expect("a last level"),
        100,
        "the bottom one is the whole of it"
    );
    assert!(
        VOLUME_CHOICES.windows(2).all(|pair| pair[0] < pair[1]),
        "every level is louder than the one above it: {VOLUME_CHOICES:?}"
    );
    for default in [DEFAULT_VIDEO_VOLUME, DEFAULT_AUDIO_VOLUME] {
        assert!(
            VOLUME_CHOICES.contains(&default),
            "{default}% is marked as a default and is no item of the menu"
        );
    }

    for (index, base) in bases.iter().enumerate() {
        for above in &bases[..index] {
            assert!(
                above + width <= *base,
                "the range at {base} overlaps the one at {above}"
            );
        }
    }

    // `ID_TRAY_TYPE_AUDIO` (Preview Audio toggle) is a single row outside both volume
    // ranges: a collision would turn the sound kind off where a volume click was meant.
    for base in bases {
        assert!(
            !(base..base + width).contains(&ID_TRAY_TYPE_AUDIO),
            "the sound gate's id is inside the range at {base}"
        );
    }

    // `Audio → Seek` (`ID_TRAY_AUDIO_SEEK_BASE`, `AUDIO_SEEK_CHOICES` wide) is a range of its
    // own allocated right after the two volume ranges and sharing no id with them; the
    // pin-mode seek range follows it (see the seek tests below).
    let seek = ID_TRAY_AUDIO_SEEK_BASE..ID_TRAY_AUDIO_SEEK_BASE + AUDIO_SEEK_CHOICES.len() as u16;
    for base in bases {
        let range = base..base + width;
        assert!(
            !range.contains(&seek.start) && !seek.contains(&range.start),
            "the ranges {range:?} and {seek:?} overlap"
        );
    }
}

/// `Audio → Seek` (`submenus::append_seek_menu_renamed`, `audio_seek_label`):
/// `AUDIO_SEEK_CHOICES` order `Remember (Default)`, `From the Start`, `From the Middle`,
/// `Random`; exactly `DEFAULT_AUDIO_SEEK` (`Remember`) marked; `audio_seek_at` round-trips
/// the index and returns `None` past the table.
#[test]
fn every_offered_way_of_starting_a_sound_is_one_the_setting_keeps() {
    assert_eq!(
        AUDIO_SEEK_CHOICES.map(audio_seek_label),
        [
            "Remember (Default)".to_string(),
            "From the Start".to_string(),
            "From the Middle".to_string(),
            "Random".to_string()
        ]
    );

    let marked: Vec<AudioSeek> = AUDIO_SEEK_CHOICES
        .iter()
        .copied()
        .filter(|seek| audio_seek_label(*seek).ends_with(" (Default)"))
        .collect();

    assert_eq!(
        marked,
        [DEFAULT_AUDIO_SEEK],
        "the way the setting starts at is the way the menu marks"
    );

    for (index, seek) in AUDIO_SEEK_CHOICES.iter().enumerate() {
        assert_eq!(audio_seek_at(index as u16), Some(*seek));
    }

    assert_eq!(
        audio_seek_at(AUDIO_SEEK_CHOICES.len() as u16),
        None,
        "an id past the last item is not one the menu offered"
    );

    // `AUDIO_SEEK_CHOICES.len() == 4` pins the table to all four `AudioSeek` variants: a
    // missing variant is reachable only by hand-editing `config.ini`, a stray one has no
    // menu words.
    assert_eq!(
        AUDIO_SEEK_CHOICES.len(),
        4,
        "every way of starting a sound is offered: {AUDIO_SEEK_CHOICES:?}"
    );
    assert!(
        AUDIO_SEEK_CHOICES.contains(&DEFAULT_AUDIO_SEEK),
        "the way the setting starts at is one of the items"
    );
}

/// `Audio → Pin Mode → Seek` (`submenus::append_pin_seek_menu_renamed`,
/// `pin_mode_audio_seek_label`): the same four `AUDIO_SEEK_CHOICES` rows as `Audio → Seek`,
/// but marks `DEFAULT_PIN_MODE_AUDIO_SEEK` (`AudioSeek::Start` -> `From the Start (Default)`)
/// instead of `DEFAULT_AUDIO_SEEK` (`Remember`); `audio_seek_at` round-trips the index.
#[test]
fn every_offered_way_of_starting_a_pinned_sound_is_one_the_setting_keeps() {
    assert_eq!(
        AUDIO_SEEK_CHOICES.map(pin_mode_audio_seek_label),
        [
            "Remember".to_string(),
            "From the Start (Default)".to_string(),
            "From the Middle".to_string(),
            "Random".to_string()
        ]
    );

    let marked: Vec<AudioSeek> = AUDIO_SEEK_CHOICES
        .iter()
        .copied()
        .filter(|seek| pin_mode_audio_seek_label(*seek).ends_with(" (Default)"))
        .collect();

    assert_eq!(
        marked,
        [DEFAULT_PIN_MODE_AUDIO_SEEK],
        "the way the pin's setting starts at is the way the pin's menu marks"
    );

    assert_eq!(
        DEFAULT_PIN_MODE_AUDIO_SEEK,
        AudioSeek::Start,
        "the pin's menu marks the beginning, not where a sound was left"
    );

    for (index, seek) in AUDIO_SEEK_CHOICES.iter().enumerate() {
        assert_eq!(audio_seek_at(index as u16), Some(*seek));
    }

    assert_eq!(
        audio_seek_at(AUDIO_SEEK_CHOICES.len() as u16),
        None,
        "an id past the last item is not one the menu offered"
    );

    // `ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE` and `ID_TRAY_AUDIO_SEEK_BASE` are disjoint, and
    // neither overlaps either `VOLUME_CHOICES` range.
    let pinned = ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE
        ..ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE + AUDIO_SEEK_CHOICES.len() as u16;
    let hover = ID_TRAY_AUDIO_SEEK_BASE..ID_TRAY_AUDIO_SEEK_BASE + AUDIO_SEEK_CHOICES.len() as u16;
    assert!(
        !pinned.contains(&hover.start) && !hover.contains(&pinned.start),
        "the ranges {pinned:?} and {hover:?} overlap"
    );

    for base in [ID_TRAY_VIDEO_VOLUME_BASE, ID_TRAY_AUDIO_VOLUME_BASE] {
        let range = base..base + VOLUME_CHOICES.len() as u16;
        assert!(
            !range.contains(&pinned.start) && !pinned.contains(&range.start),
            "the ranges {range:?} and {pinned:?} overlap"
        );
    }
}

/// `end_of_file_label` over `PIN_END_OF_FILE_CHOICES` = `Pause`, `Loop (Default)`, `Jump`.
/// GOTCHA: the third variant is `PinEndOfFile::Continue` but its label is `Jump`. Both
/// `DEFAULT_PIN_MODE_VIDEO_END_OF_FILE` and `DEFAULT_PIN_MODE_AUDIO_END_OF_FILE` are `Loop`,
/// so both kinds mark the same row.
#[test]
fn every_end_of_a_pinned_file_says_what_it_does() {
    assert_eq!(
        PIN_END_OF_FILE_CHOICES
            .map(|end| end_of_file_label(end, DEFAULT_PIN_MODE_VIDEO_END_OF_FILE)),
        [
            "Pause".to_string(),
            "Loop (Default)".to_string(),
            "Jump".to_string(),
        ]
    );

    assert_eq!(
        DEFAULT_PIN_MODE_VIDEO_END_OF_FILE, DEFAULT_PIN_MODE_AUDIO_END_OF_FILE,
        "a film and a sound start at the same end of file, so the two rows are marked alike"
    );
}

/// The three `Timing` ranges (`ID_TRAY_DELAY_BASE`, `ID_TRAY_REHOVER_DELAY_BASE`,
/// `ID_TRAY_SETTLING_DELAY_BASE`) are each `TIMING_DELAY_CHOICES_MS.len()` wide and
/// non-overlapping (`above + width <= next base`). Table: ascending ms `0`..=`1000`;
/// contains every `DEFAULT_*_DELAY_MS`; `timing_delay_at` round-trips the index, `None` past
/// the end.
#[test]
fn the_three_timing_submenus_carry_a_range_apiece() {
    let bases = [
        ID_TRAY_DELAY_BASE,
        ID_TRAY_REHOVER_DELAY_BASE,
        ID_TRAY_SETTLING_DELAY_BASE,
    ];
    let width = TIMING_DELAY_CHOICES_MS.len() as u16;

    // Table ascending: 0 ms first, 1000 ms last, strictly increasing.
    assert_eq!(TIMING_DELAY_CHOICES_MS[0], 0, "the topmost item is no wait");
    assert_eq!(
        *TIMING_DELAY_CHOICES_MS.last().expect("a last delay"),
        1000,
        "the bottom one is a whole second"
    );
    assert!(
        TIMING_DELAY_CHOICES_MS
            .windows(2)
            .all(|pair| pair[0] < pair[1]),
        "every delay is larger than the one above it: {TIMING_DELAY_CHOICES_MS:?}"
    );

    // Every `DEFAULT_*_DELAY_MS` must be in the table; otherwise the setting starts with
    // no row marked.
    for default_ms in [
        DEFAULT_HOVER_DELAY_MS,
        DEFAULT_SAME_FILE_REHOVER_DELAY_MS,
        DEFAULT_SETTLING_DELAY_MS,
    ] {
        assert!(
            TIMING_DELAY_CHOICES_MS.contains(&default_ms),
            "{default_ms} ms is marked as a default and is no item of the menu"
        );
    }

    for (index, base) in bases.iter().enumerate() {
        for above in &bases[..index] {
            assert!(
                above + width <= *base,
                "the range at {base} overlaps the one at {above}"
            );
        }
    }

    for (position, delay_ms) in TIMING_DELAY_CHOICES_MS.iter().enumerate() {
        assert_eq!(
            timing_delay_at(position as u16),
            Some(*delay_ms),
            "an item resolves back to the delay it was listed for"
        );
    }

    assert_eq!(
        timing_delay_at(width),
        None,
        "an id past the last item is not one the menu offered"
    );
}

/// `Avoid` (`submenus::append_avoid_menu`, `avoid_label`): `AVOID_CHOICES` order `Nothing`,
/// `Filename (Default)`, `Filename Column`, `Details`; exactly `DEFAULT_AVOID_MODE` marked;
/// `avoid_mode_at` round-trips the index, `None` past the table.
#[test]
fn every_offered_avoid_mode_is_one_the_setting_keeps() {
    assert_eq!(
        AVOID_CHOICES.map(avoid_label),
        [
            "Nothing".to_string(),
            "Filename (Default)".to_string(),
            "Filename Column".to_string(),
            "Details".to_string()
        ]
    );

    let marked: Vec<AvoidMode> = AVOID_CHOICES
        .iter()
        .copied()
        .filter(|mode| avoid_label(*mode).ends_with(" (Default)"))
        .collect();

    assert_eq!(
        marked,
        [DEFAULT_AVOID_MODE],
        "the way the setting starts at is the way the menu marks"
    );

    for (index, mode) in AVOID_CHOICES.iter().enumerate() {
        assert_eq!(avoid_mode_at(index as u16), Some(*mode));
    }

    assert_eq!(
        avoid_mode_at(AVOID_CHOICES.len() as u16),
        None,
        "an id past the last item is not one the menu offered"
    );
}

/// `ID_TRAY_AVOID_BASE..+AVOID_CHOICES.len()` is disjoint from the seven `… Scaling` ranges
/// (`ID_TRAY_*_SCALE_BASE`, `DOCUMENT_SCALE_CHOICES.len()` wide) and sits after the
/// placement rows (`avoid.start > ID_TRAY_POSITION_BEST`); the seven document-scale ranges
/// are pairwise disjoint too.
#[test]
fn the_avoid_submenu_carries_ids_of_its_own() {
    let avoid = ID_TRAY_AVOID_BASE..ID_TRAY_AVOID_BASE + AVOID_CHOICES.len() as u16;
    let document_scales = [
        ID_TRAY_VECTOR_SCALE_BASE,
        ID_TRAY_TEXT_SCALE_BASE,
        ID_TRAY_EBOOK_SCALE_BASE,
        ID_TRAY_DOCUMENT_SCALE_BASE,
        ID_TRAY_FONT_SCALE_BASE,
        ID_TRAY_DESIGN_SCALE_BASE,
        ID_TRAY_MODEL_SCALE_BASE,
    ]
    .map(|base| base..base + DOCUMENT_SCALE_CHOICES.len() as u16);

    for range in &document_scales {
        assert!(
            !range.contains(&avoid.start) && !avoid.contains(&range.start),
            "the ranges {range:?} and {avoid:?} overlap"
        );
    }
    assert!(
        avoid.start > ID_TRAY_POSITION_BEST,
        "the avoid items are listed after the position choices"
    );

    // The seven document-scale ranges are pairwise disjoint.
    for (index, range) in document_scales.iter().enumerate() {
        for other in document_scales.iter().skip(index + 1) {
            assert!(
                !range.contains(&other.start) && !other.contains(&range.start),
                "the ranges {range:?} and {other:?} overlap"
            );
        }
    }
}

/// `ID_TRAY_RENDER_HTML` is a single row directly after the Markdown rows
/// (`ID_TRAY_MARKDOWN_RENDERED`, `ID_TRAY_MARKDOWN_SOURCE`) and outside every submenu range
/// checked here (background halves, `Scale`, engine-idle).
/// CONTRACT: `AppConfig::default().render_html == DEFAULT_RENDER_HTML` (`false`, a page shown
/// as markup). The row reads `snap.render_html` (config, not a cached flip) and
/// `src/shell/tray/commands/toggles.rs::toggle_render_html` flips that same setting.
#[test]
fn the_render_html_row_is_an_id_of_its_own() {
    for other in [
        ID_TRAY_THEME_LIGHT,
        ID_TRAY_THEME_DARK,
        ID_TRAY_MARKDOWN_RENDERED,
        ID_TRAY_MARKDOWN_SOURCE,
        ID_TRAY_FONT_100,
        ID_TRAY_TYPE_IMAGES,
        ID_TRAY_TYPE_TEXT,
        ID_TRAY_VECTOR_BACKGROUND_BASE,
        ID_TRAY_IMAGE_BACKGROUND_BASE,
    ] {
        assert_ne!(
            ID_TRAY_RENDER_HTML, other,
            "the text preview's rows share the id {other}"
        );
    }

    const _: () = assert!(
        ID_TRAY_RENDER_HTML > ID_TRAY_MARKDOWN_SOURCE,
        "the row is listed after the Markdown popup it hangs beside"
    );

    // The row must fall outside every range checked here (background halves, `Scale`,
    // engine-idle) so only its own arm in `tray_window_proc`
    // (`src/shell/tray/event_loop.rs`) can match the id.
    for (base, len) in [
        (
            ID_TRAY_IMAGE_BACKGROUND_BASE,
            BACKGROUND_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_VECTOR_BACKGROUND_BASE,
            BACKGROUND_CHOICES.len() as u16,
        ),
        (ID_TRAY_SCALE_BASE, BITMAP_SCALE_CHOICES.len() as u16),
        (ID_TRAY_ENGINE_IDLE_BASE, ENGINE_IDLE_CHOICES.len() as u16),
        (
            ID_TRAY_HTML_BACKGROUND_BASE,
            HTML_BACKGROUND_CHOICES.len() as u16,
        ),
    ] {
        assert!(
            !(base..base + len).contains(&ID_TRAY_RENDER_HTML),
            "the row is inside the {base} range, so a click on it is read as that row's"
        );
    }

    let defaults = crate::config::config::AppConfig::default();
    assert_eq!(
        defaults.render_html, DEFAULT_RENDER_HTML,
        "a fresh install shows a page as its markup"
    );
}

/// `document_scale_label` over `DOCUMENT_SCALE_CHOICES` = `Fit to Screen`, `75%`, `50%`, `25%`,
/// `10%`; `(Default)` sits on whichever row equals the setting's own `DEFAULT_*` constant.
/// Spot-checks marking for `DEFAULT_VECTOR_SCALE`, `DEFAULT_EBOOK_SCALE`,
/// `DEFAULT_DOCUMENT_SCALE` and `DEFAULT_FONT_SCALE`; `document_scale_at` round-trips the
/// index, `None` past the table.
#[test]
fn every_offered_document_scale_is_one_the_setting_keeps() {
    let drawing_default = DEFAULT_VECTOR_SCALE;

    assert_eq!(
        DOCUMENT_SCALE_CHOICES.map(|scale| document_scale_label(scale, drawing_default)),
        [
            "Fit to Screen (Default)".to_string(),
            "75%".to_string(),
            "50%".to_string(),
            "25%".to_string(),
            "10%".to_string(),
        ]
    );

    for default in [
        drawing_default,
        DEFAULT_EBOOK_SCALE,
        DEFAULT_DOCUMENT_SCALE,
        DEFAULT_FONT_SCALE,
    ] {
        assert_eq!(
            DOCUMENT_SCALE_CHOICES.map(|scale| document_scale_label(scale, default)),
            [
                if default == PreviewScale::FitToScreen {
                    "Fit to Screen (Default)"
                } else {
                    "Fit to Screen"
                },
                "75%",
                if default == PreviewScale::Percent(50) {
                    "50% (Default)"
                } else {
                    "50%"
                },
                "25%",
                "10%",
            ]
            .map(String::from),
            "one share is marked the default at {default:?}"
        );
    }

    for (index, scale) in DOCUMENT_SCALE_CHOICES.iter().enumerate() {
        assert_eq!(document_scale_at(index as u16), Some(*scale));
    }

    assert_eq!(
        document_scale_at(DOCUMENT_SCALE_CHOICES.len() as u16),
        None,
        "an id past the last item is not one the menu offered"
    );
}

/// CONTRACT: every `DOCUMENT_SCALE_CHOICES` entry round-trips `PreviewScale::as_str` ->
/// `PreviewScale::from_str`, so a picked share survives a `config.ini` reload.
#[test]
fn every_offered_document_scale_round_trips_through_the_file() {
    for scale in DOCUMENT_SCALE_CHOICES {
        let written = scale.as_str();

        assert_eq!(
            PreviewScale::from_str(&written),
            Some(scale),
            "`{written}` read back"
        );
    }
}

/// The five cache ranges (`ID_TRAY_IMAGE_CACHE_BASE`, `ID_TRAY_DOCUMENT_CACHE_BASE`,
/// `ID_TRAY_IMAGE_DISK_CACHE_BASE`, `ID_TRAY_GENERAL_DISK_CACHE_BASE`,
/// `ID_TRAY_OTHERS_CACHE_BASE`) plus the theme-custom range are pairwise disjoint, and the
/// seven document-scale ranges overlap none of them.
#[test]
fn the_document_scale_ranges_are_not_another_submenus_range() {
    let caches = [
        ID_TRAY_IMAGE_CACHE_BASE
            ..ID_TRAY_IMAGE_CACHE_BASE + IMAGE_CACHE_SIZE_CHOICES_MB.len() as u16,
        ID_TRAY_DOCUMENT_CACHE_BASE
            ..ID_TRAY_DOCUMENT_CACHE_BASE + DISK_CACHE_SIZE_CHOICES_MB.len() as u16,
        ID_TRAY_IMAGE_DISK_CACHE_BASE
            ..ID_TRAY_IMAGE_DISK_CACHE_BASE + DISK_CACHE_SIZE_CHOICES_MB.len() as u16,
        ID_TRAY_GENERAL_DISK_CACHE_BASE
            ..ID_TRAY_GENERAL_DISK_CACHE_BASE + DISK_CACHE_SIZE_CHOICES_MB.len() as u16,
        // The one cache under `Memory` that is not a stack of frames: parsed page text,
        // archive listings and the picture the ImageMagick converter develops
        // (`src/others_cache.rs`).
        ID_TRAY_OTHERS_CACHE_BASE
            ..ID_TRAY_OTHERS_CACHE_BASE + OTHERS_CACHE_SIZE_CHOICES_MB.len() as u16,
        ID_TRAY_THEME_CUSTOM_BASE..ID_TRAY_THEME_CUSTOM_BASE + ids::MAX_TRAY_CUSTOM_THEMES as u16,
    ];

    for (index, cache) in caches.iter().enumerate() {
        for other in &caches[index + 1..] {
            assert!(
                !cache.contains(&other.start) && !other.contains(&cache.start),
                "the ranges {cache:?} and {other:?} overlap"
            );
        }
    }

    for base in [
        ID_TRAY_VECTOR_SCALE_BASE,
        ID_TRAY_TEXT_SCALE_BASE,
        ID_TRAY_EBOOK_SCALE_BASE,
        ID_TRAY_DOCUMENT_SCALE_BASE,
        ID_TRAY_FONT_SCALE_BASE,
        ID_TRAY_DESIGN_SCALE_BASE,
        ID_TRAY_MODEL_SCALE_BASE,
    ] {
        let scales = base..base + DOCUMENT_SCALE_CHOICES.len() as u16;

        for other in &caches {
            assert!(
                !other.contains(&base) && !scales.contains(&other.start),
                "the ranges {scales:?} and {other:?} overlap"
            );
        }
    }
}

/// `cache_size_label(mb, default_mb)`: `>= 1024` and a multiple of 1024 -> `N GB`, otherwise
/// `N MB`; ` (Default)` only when `mb == default_mb` (`128 MB (Default)` for
/// `DEFAULT_IMAGE_CACHE_MB`).
#[test]
fn a_cache_size_is_named_in_the_unit_that_reads_best() {
    for (megabytes, label) in [
        (131072, "128 GB"),
        (16384, "16 GB"),
        (4096, "4 GB"),
        (1024, "1 GB"),
        (512, "512 MB"),
        (0, "0 MB"),
    ] {
        assert_eq!(cache_size_label(megabytes, DEFAULT_IMAGE_CACHE_MB), label);
    }

    assert_eq!(
        cache_size_label(DEFAULT_IMAGE_CACHE_MB, DEFAULT_IMAGE_CACHE_MB),
        "128 MB (Default)"
    );
}

/// First item of each cache table equals its clamp ceiling:
/// `IMAGE_CACHE_SIZE_CHOICES_MB[0] == MAX_IMAGE_CACHE_MB`, and `DISK_CACHE_SIZE_CHOICES_MB[0]`
/// equals `MAX_DOCUMENT_CACHE_MB`, `MAX_IMAGE_DISK_CACHE_MB` and `MAX_GENERAL_DISK_CACHE_MB`.
/// WHY: the setters clamp with `sanitize_*_cache_mb`, so a top row above its ceiling would
/// write a different size than it named.
#[test]
fn the_largest_cache_size_is_one_the_setting_keeps() {
    assert_eq!(
        IMAGE_CACHE_SIZE_CHOICES_MB[0], MAX_IMAGE_CACHE_MB,
        "the memory cache's largest item"
    );

    for cap in [
        MAX_DOCUMENT_CACHE_MB,
        MAX_IMAGE_DISK_CACHE_MB,
        MAX_GENERAL_DISK_CACHE_MB,
    ] {
        assert_eq!(
            DISK_CACHE_SIZE_CHOICES_MB[0], cap,
            "a disk cache's largest item"
        );
    }
}

/// `OTHERS_CACHE_SIZE_CHOICES_MB`: `MAX_OTHERS_CACHE_MB` at the top down to `0` (cache off),
/// contains `DEFAULT_OTHERS_CACHE_MB` (labelled `128 MB (Default)`).
/// WHY size not count: `src/others_cache.rs::trim` bounds parsed documents, listing texts,
/// archive listings and the developed ImageMagick PNG under one byte budget.
#[test]
fn the_others_budget_offers_sizes_the_setting_keeps() {
    assert_eq!(
        OTHERS_CACHE_SIZE_CHOICES_MB[0], MAX_OTHERS_CACHE_MB,
        "the largest size offered is the largest the setting keeps"
    );

    assert_eq!(
        cache_size_label(DEFAULT_OTHERS_CACHE_MB, DEFAULT_OTHERS_CACHE_MB),
        "128 MB (Default)",
        "the size the app starts at is the one marked"
    );

    assert!(
        OTHERS_CACHE_SIZE_CHOICES_MB.contains(&DEFAULT_OTHERS_CACHE_MB),
        "and it is one of the sizes offered, so the mark has an item to sit on"
    );

    assert_eq!(
        *OTHERS_CACHE_SIZE_CHOICES_MB
            .last()
            .expect("a smallest size is offered"),
        0,
        "a budget of nothing is a cache switched off rather than a size to be corrected"
    );

    // `respect_away_timer` (the row beside `Others`): an absent key keeps
    // `DEFAULT_RESPECT_AWAY_TIMER` (`true`), so an older `config.ini` still flushes caches on
    // away (`src/app/away_flush.rs`).
    let default = crate::config::config::AppConfig::default().respect_away_timer;
    assert_eq!(
        default, DEFAULT_RESPECT_AWAY_TIMER,
        "the default is written down once, in `defaults`"
    );
    assert!(default, "the flush is made where the app starts");
}

/// `ID_TRAY_SCALE_BASE`, `ID_TRAY_VIDEO_SCALE_BASE`, `ID_TRAY_ANIMATED_SCALE_BASE` are each
/// `BITMAP_SCALE_CHOICES.len()` wide, pairwise disjoint, and disjoint from all eight
/// display-share ranges (the seven document scales + `ID_TRAY_AUDIO_SCALE_BASE`).
/// `bitmap_scale_at` and `audio_scale_at` round-trip their table index, `None` past the end;
/// `AUDIO_SCALE_CHOICES` overlaps none of the seven document-scale ranges.
#[test]
fn the_bitmap_scaling_submenus_carry_ids_of_their_own() {
    let bitmap_bases = [
        ID_TRAY_SCALE_BASE,
        ID_TRAY_VIDEO_SCALE_BASE,
        ID_TRAY_ANIMATED_SCALE_BASE,
    ];
    let ranges: Vec<(u16, u16)> = bitmap_bases
        .iter()
        .map(|base| (*base, base + BITMAP_SCALE_CHOICES.len() as u16))
        .collect();
    let font_scales = (
        ID_TRAY_FONT_SCALE_BASE,
        ID_TRAY_FONT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
    );
    let design_scales = (
        ID_TRAY_DESIGN_SCALE_BASE,
        ID_TRAY_DESIGN_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
    );
    let model_scales = (
        ID_TRAY_MODEL_SCALE_BASE,
        ID_TRAY_MODEL_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
    );
    let ebook_scales = (
        ID_TRAY_EBOOK_SCALE_BASE,
        ID_TRAY_EBOOK_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
    );
    let document_scales = (
        ID_TRAY_DOCUMENT_SCALE_BASE,
        ID_TRAY_DOCUMENT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
    );
    let vector_scales = (
        ID_TRAY_VECTOR_SCALE_BASE,
        ID_TRAY_VECTOR_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
    );
    let text_scales = (
        ID_TRAY_TEXT_SCALE_BASE,
        ID_TRAY_TEXT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
    );
    let audio_scales = (
        ID_TRAY_AUDIO_SCALE_BASE,
        ID_TRAY_AUDIO_SCALE_BASE + AUDIO_SCALE_CHOICES.len() as u16,
    );

    let overlaps = |ours: (u16, u16), theirs: (u16, u16)| {
        (ours.0 < theirs.1 && theirs.0 < ours.1).then_some((ours, theirs))
    };

    for (index, range) in ranges.iter().enumerate() {
        for other in ranges.iter().skip(index + 1) {
            assert_eq!(
                overlaps(*range, *other),
                None,
                "the ranges {range:?} and {other:?} overlap"
            );
        }

        for document in [
            font_scales,
            design_scales,
            model_scales,
            ebook_scales,
            document_scales,
            vector_scales,
            text_scales,
            audio_scales,
        ] {
            assert_eq!(
                overlaps(*range, document),
                None,
                "the range {range:?} and the display shares {document:?} overlap"
            );
        }
    }

    for base in bitmap_bases {
        for (index, scale) in BITMAP_SCALE_CHOICES.iter().enumerate() {
            assert_eq!(bitmap_scale_at(index as u16), Some(*scale));
        }

        assert_eq!(
            bitmap_scale_at(BITMAP_SCALE_CHOICES.len() as u16),
            None,
            "an id past the last item of the range at {base} is not one it offered"
        );
    }

    // `AUDIO_SCALE_CHOICES` are display shares (like the document scales) allocated inside
    // the `*_SCALE_BASE` block; the range must overlap none of the seven document-scale
    // ranges.
    for document in [
        font_scales,
        design_scales,
        model_scales,
        ebook_scales,
        document_scales,
        vector_scales,
        text_scales,
    ] {
        assert_eq!(
            overlaps(audio_scales, document),
            None,
            "the range {audio_scales:?} and the display shares {document:?} overlap"
        );
    }

    for (index, scale) in AUDIO_SCALE_CHOICES.iter().enumerate() {
        assert_eq!(audio_scale_at(index as u16), Some(*scale));
    }

    assert_eq!(
        audio_scale_at(AUDIO_SCALE_CHOICES.len() as u16),
        None,
        "an id past the last item of the range at {ID_TRAY_AUDIO_SCALE_BASE} is not one it offered"
    );
}

/// Exact menu-label strings: `pin_update_label`, `pin_nav_label`, `remember_volume_label`,
/// `update_available_label` (`portable()` is always false under `cfg(test)`),
/// `system_menu_label`, `preview_mode_label` (Both/HoverPromotion/HoverOnly/PinOnly),
/// `toggle_key_target_label` (HoverOnly carries `(Default)`), `toggle_key_menu_label`.
#[test]
fn the_renamed_rows_say_what_they_do() {
    assert_eq!(pin_update_label(), "Follow Selection");
    assert_eq!(
        pin_nav_label(crate::config::config::PinNavFileTypes::All),
        "All Files"
    );
    assert_eq!(
        pin_nav_label(crate::config::config::PinNavFileTypes::Category),
        "Same Category"
    );
    assert_eq!(remember_volume_label(), "Remember Level");
    assert_eq!(update_available_label("0.3.4"), "Update Available (v0.3.4)");
    assert_eq!(system_menu_label("0.4.0"), "System (v0.4.0)");
    assert_eq!(preview_mode_label(PreviewMode::Both), "Both Mode (Default)");
    assert_eq!(
        preview_mode_label(PreviewMode::HoverPromotion),
        "Hover Preview + Promotion"
    );
    assert_eq!(
        preview_mode_label(PreviewMode::HoverOnly),
        "Hover Preview Only"
    );
    assert_eq!(preview_mode_label(PreviewMode::PinOnly), "Pin Mode Only");
    assert_eq!(
        toggle_key_target_label(ToggleKeyTarget::Both),
        "Toggle Both Modes"
    );
    assert_eq!(
        toggle_key_target_label(ToggleKeyTarget::HoverOnly),
        "Toggle Hover Preview Only (Default)"
    );
    assert_eq!(
        toggle_key_target_label(ToggleKeyTarget::PinOnly),
        "Toggle Pin Mode Only"
    );
    assert_eq!(toggle_key_menu_label("f7"), "Toggle Key (F7)");
}

/// INVARIANT: `ID_TRAY_AUDIO_SCALE_BASE..+AUDIO_SCALE_CHOICES.len()` overlaps no other id
/// the tray hands out — the ten other `*_SCALE_BASE` ranges, zoom-background, avoid, the 3
/// timing delays + tick, away timer, 5 engine-idle ranges, 5 cache ranges, theme-custom span,
/// codec/install/mpv/ffmpeg/video-engine bases, font-size ids and every single-row command —
/// and those do not overlap each other either.
/// WHY exhaustive: holding the audio range against the scale ranges alone missed a range
/// landing on the reset rows.
#[test]
fn the_audio_scaling_range_sits_apart_from_every_other_id() {
    let audio_scales = (
        ID_TRAY_AUDIO_SCALE_BASE,
        ID_TRAY_AUDIO_SCALE_BASE + AUDIO_SCALE_CHOICES.len() as u16,
    );

    // Half-open `(start, end)` spans matching how `tray_window_proc`
    // (`src/shell/tray/event_loop.rs`) matches ranges: `base + choices.len()` for a submenu,
    // `(id, id + 1)` for a single row.
    let mut others: Vec<(u16, u16)> = vec![
        // Bitmap and document scale ranges (`base + choices.len()`).
        (
            ID_TRAY_SCALE_BASE,
            ID_TRAY_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_VIDEO_SCALE_BASE,
            ID_TRAY_VIDEO_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_ANIMATED_SCALE_BASE,
            ID_TRAY_ANIMATED_SCALE_BASE + BITMAP_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_VECTOR_SCALE_BASE,
            ID_TRAY_VECTOR_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_EBOOK_SCALE_BASE,
            ID_TRAY_EBOOK_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_DOCUMENT_SCALE_BASE,
            ID_TRAY_DOCUMENT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_FONT_SCALE_BASE,
            ID_TRAY_FONT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_DESIGN_SCALE_BASE,
            ID_TRAY_DESIGN_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_MODEL_SCALE_BASE,
            ID_TRAY_MODEL_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_TEXT_SCALE_BASE,
            ID_TRAY_TEXT_SCALE_BASE + DOCUMENT_SCALE_CHOICES.len() as u16,
        ),
        // Zoom-background range (`ZOOM_BACKGROUND_CHOICES`, 3 of the 4 backdrops).
        (
            ID_TRAY_ZOOM_BACKGROUND_BASE,
            ID_TRAY_ZOOM_BACKGROUND_BASE + ZOOM_BACKGROUND_CHOICES.len() as u16,
        ),
        // Avoid range (`AVOID_CHOICES`).
        (
            ID_TRAY_AVOID_BASE,
            ID_TRAY_AVOID_BASE + AVOID_CHOICES.len() as u16,
        ),
        // Five engine-idle (`… TTL`) ranges, one per base.
        (
            ID_TRAY_MPV_IDLE_BASE,
            ID_TRAY_MPV_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_ENGINE_IDLE_BASE,
            ID_TRAY_ENGINE_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_WEBVIEW_IDLE_BASE,
            ID_TRAY_WEBVIEW_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_WEBVIEW_PDF_IDLE_BASE,
            ID_TRAY_WEBVIEW_PDF_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16,
        ),
        (
            ID_TRAY_F3D_IDLE_BASE,
            ID_TRAY_F3D_IDLE_BASE + ENGINE_IDLE_CHOICES.len() as u16,
        ),
        // Five cache ranges, one per cache.
        (
            ID_TRAY_IMAGE_CACHE_BASE,
            ID_TRAY_IMAGE_CACHE_BASE + IMAGE_CACHE_SIZE_CHOICES_MB.len() as u16,
        ),
        (
            ID_TRAY_OTHERS_CACHE_BASE,
            ID_TRAY_OTHERS_CACHE_BASE + OTHERS_CACHE_SIZE_CHOICES_MB.len() as u16,
        ),
        (
            ID_TRAY_DOCUMENT_CACHE_BASE,
            ID_TRAY_DOCUMENT_CACHE_BASE + DISK_CACHE_SIZE_CHOICES_MB.len() as u16,
        ),
        (
            ID_TRAY_IMAGE_DISK_CACHE_BASE,
            ID_TRAY_IMAGE_DISK_CACHE_BASE + DISK_CACHE_SIZE_CHOICES_MB.len() as u16,
        ),
        (
            ID_TRAY_GENERAL_DISK_CACHE_BASE,
            ID_TRAY_GENERAL_DISK_CACHE_BASE + DISK_CACHE_SIZE_CHOICES_MB.len() as u16,
        ),
        // Three timing-delay ranges + the explorer-poll tick range.
        (
            ID_TRAY_DELAY_BASE,
            ID_TRAY_DELAY_BASE + TIMING_DELAY_CHOICES_MS.len() as u16,
        ),
        (
            ID_TRAY_REHOVER_DELAY_BASE,
            ID_TRAY_REHOVER_DELAY_BASE + TIMING_DELAY_CHOICES_MS.len() as u16,
        ),
        (
            ID_TRAY_SETTLING_DELAY_BASE,
            ID_TRAY_SETTLING_DELAY_BASE + TIMING_DELAY_CHOICES_MS.len() as u16,
        ),
        (
            ID_TRAY_TICK_BASE,
            ID_TRAY_TICK_BASE + TICK_CHOICES_MS.len() as u16,
        ),
        // Away-timer range + the whole theme-custom span
        // (`ID_TRAY_THEME_CUSTOM_BASE..ID_TRAY_IMAGE_CACHE_BASE`).
        (
            ID_TRAY_AFK_TIMER_BASE,
            ID_TRAY_AFK_TIMER_BASE + AFK_TIMER_CHOICES_SECS.len() as u16,
        ),
        (ID_TRAY_THEME_CUSTOM_BASE, ID_TRAY_IMAGE_CACHE_BASE),
        // Codec (`Components`) range, `CODEC_COMMANDS` wide.
        (ID_TRAY_CODEC_BASE, ID_TRAY_CODEC_BASE + CODEC_COMMANDS),
        // `Components → Install` range (`INSTALL_COMMANDS`): ids index `codecs::installable()`
        // (what can be installed, not only what is missing) and run with `winget`.
        (
            ID_TRAY_INSTALL_BASE,
            ID_TRAY_INSTALL_BASE + INSTALL_COMMANDS,
        ),
        // MPV install-path range (`MPV_COMMANDS` = 16): detected installs + picker row.
        (ID_TRAY_MPV_BASE, ID_TRAY_MPV_BASE + MPV_COMMANDS),
        // FFmpeg install-path range (`ids::FFMPEG_COMMANDS` = 16), same shape
        // (`submenus::video_path_items`).
        (
            ids::ID_TRAY_FFMPEG_PATH_BASE,
            ids::ID_TRAY_FFMPEG_PATH_BASE + ids::FFMPEG_COMMANDS,
        ),
        // Video-engine range: `VIDEO_ENGINE_CHOICES.len()` wide (one id per engine).
        // `define_tray_ids!` allocates sequentially, so adding a variant shifts later bases.
        (
            ID_TRAY_VIDEO_ENGINE_BASE,
            ID_TRAY_VIDEO_ENGINE_BASE + VIDEO_ENGINE_CHOICES.len() as u16,
        ),
    ];
    // Font-size rows: each `(percent, id)` in `FONT_SIZE_CHOICES` as the one-id span
    // `(id, id + 1)`.
    others.extend(FONT_SIZE_CHOICES.map(|(_, id)| (id, id + 1)));
    // Every single-row command (`(id, id + 1)`), including the reset pair, update check,
    // volume switches, hardware-acceleration row and the remaining lone rows.
    others.extend(
        [
            ID_TRAY_RESET_SETTINGS,
            ID_TRAY_RESET_LISTS,
            ID_TRAY_CHECK_UPDATES,
            ID_TRAY_SILENT_AUTO_UPDATE,
            ID_TRAY_NORMALIZE_VOLUME,
            ID_TRAY_NORMALIZE_VIDEO_VOLUME,
            ID_TRAY_REMEMBER_VOLUME,
            ID_TRAY_REMEMBER_VIDEO_VOLUME,
            ID_TRAY_VIDEO_SUBTITLES,
            ID_TRAY_VIDEO_HW_ACCEL,
            ID_TRAY_RESPECT_AWAY_TIMER,
            ID_TRAY_VIDEO_LOOP,
            ID_TRAY_AUDIO_LOOP,
            ID_TRAY_VIDEO_SHUFFLE,
            ID_TRAY_AUDIO_SHUFFLE,
            ID_TRAY_IMAGE_SHUFFLE,
            ID_TRAY_PRIORITIZE_KEYBOARD,
            ID_TRAY_EXIT,
            ID_TRAY_STARTUP,
            ID_TRAY_UPDATE,
            ID_TRAY_ENABLE,
            ID_TRAY_PIN_UPDATE,
            ID_TRAY_PIN_UPDATE_HOVER,
            ID_TRAY_PIN_UPDATE_TOP,
            ID_TRAY_PIN_PAUSE_AUDIO,
            ID_TRAY_PIN_RESTORE,
            ID_TRAY_PIN_PAUSE_VIDEO,
            ID_TRAY_PIN_NAV_IMAGE_ALL,
            ID_TRAY_PIN_NAV_IMAGE_CATEGORY,
            ID_TRAY_PIN_NAV_VIDEO_ALL,
            ID_TRAY_PIN_NAV_VIDEO_CATEGORY,
            ID_TRAY_PIN_NAV_AUDIO_ALL,
            ID_TRAY_PIN_NAV_AUDIO_CATEGORY,
            ID_TRAY_PIN_NAV_OTHERS_ALL,
            ID_TRAY_PIN_NAV_OTHERS_CATEGORY,
            ID_TRAY_TRIGGER_DISABLE,
            ID_TRAY_TRIGGER_ENABLE,
            ID_TRAY_TRIGGER_ENABLED,
            ID_TRAY_TRIGGER_AFFECT_PIN,
            ID_TRAY_ENGINE_OFFICE_MS,
            ids::ID_TRAY_ARTCRAFT_ENABLED,
            ID_TRAY_VIDEO_ENGINE_FALLBACK,
            ID_TRAY_POSITION_FOLLOW,
            ID_TRAY_POSITION_BEST,
            ID_TRAY_BYPASS_PLACEMENT,
            ID_TRAY_OPEN_CONFIG,
            ID_TRAY_THEME_LIGHT,
            ID_TRAY_THEME_DARK,
            ID_TRAY_MARKDOWN_RENDERED,
            ID_TRAY_MARKDOWN_SOURCE,
            ID_TRAY_RENDER_HTML,
            ID_TRAY_TEXT_SHOW_EXTENSIONLESS,
            ID_TRAY_TEXT_DONT_PREVIEW_SECRETS,
            ID_TRAY_TYPE_IMAGES,
            ID_TRAY_TYPE_VIDEOS,
            ID_TRAY_TYPE_AUDIO,
            ID_TRAY_TYPE_TEXT,
            ID_TRAY_TYPE_EBOOK,
            ID_TRAY_TYPE_ARCHIVES,
            ID_TRAY_TYPE_DOCUMENT,
            ID_TRAY_TYPE_FONTS,
            ID_TRAY_TYPE_DESIGN,
            ID_TRAY_TYPE_VECTOR,
            ID_TRAY_TYPE_MODELS,
        ]
        .map(|id| (id, id + 1)),
    );

    let overlaps = |ours: (u16, u16), theirs: (u16, u16)| {
        (ours.0 < theirs.1 && theirs.0 < ours.1).then_some((ours, theirs))
    };

    for other in &others {
        assert_eq!(
            overlaps(audio_scales, *other),
            None,
            "the audio range {audio_scales:?} and the id {other:?} overlap"
        );
    }

    for (index, range) in others.iter().enumerate() {
        for other in others.iter().skip(index + 1) {
            assert_eq!(
                overlaps(*range, *other),
                None,
                "the ranges {range:?} and {other:?} overlap"
            );
        }
    }
}

/// `bitmap_scale_label` over `BITMAP_SCALE_CHOICES` = `Fit to Screen`, `75%` .. `10%`
/// (`FitToScreenReduced`), then `400%` .. `25%` (`Percent`). INVARIANT: every row before the
/// first `PreviewScale::Percent` is a fitted-size share; for `DEFAULT_PREVIEW_SCALE`,
/// `DEFAULT_VIDEO_SCALE` and `DEFAULT_ANIMATED_SCALE` exactly one row is marked (`100%
/// (Default)`); every choice round-trips `PreviewScale::as_str` -> `from_str`.
#[test]
fn every_offered_bitmap_scale_is_one_the_setting_keeps() {
    assert_eq!(
        BITMAP_SCALE_CHOICES.map(|scale| bitmap_scale_label(scale, DEFAULT_PREVIEW_SCALE)),
        [
            "Fit to Screen".to_string(),
            "75%".to_string(),
            "50%".to_string(),
            "25%".to_string(),
            "10%".to_string(),
            "400%".to_string(),
            "300%".to_string(),
            "200%".to_string(),
            "150%".to_string(),
            "100% (Default)".to_string(),
            "50%".to_string(),
            "25%".to_string(),
        ]
    );

    // Boundary `submenus::append_bitmap_scale_menu` splits its groups at: every fitted-size
    // share first, then the first `PreviewScale::Percent` choice where `By Own Size` begins.
    let own_size_begin = BITMAP_SCALE_CHOICES
        .iter()
        .position(|choice| matches!(choice, PreviewScale::Percent(_)))
        .expect("a share of a bitmap's own size is offered");
    assert!(
        BITMAP_SCALE_CHOICES[..own_size_begin]
            .iter()
            .all(|choice| !matches!(choice, PreviewScale::Percent(_))),
        "the screen group holds the fitted-size shares alone"
    );

    for default in [
        DEFAULT_PREVIEW_SCALE,
        DEFAULT_VIDEO_SCALE,
        DEFAULT_ANIMATED_SCALE,
    ] {
        let marked: Vec<String> = BITMAP_SCALE_CHOICES
            .iter()
            .map(|scale| bitmap_scale_label(*scale, default))
            .filter(|label| label.ends_with(" (Default)"))
            .collect();

        assert_eq!(
            marked,
            [bitmap_scale_label(default, default)],
            "one share is the default at {default:?}"
        );
    }

    for scale in BITMAP_SCALE_CHOICES {
        let written = scale.as_str();

        assert_eq!(
            PreviewScale::from_str(&written),
            Some(scale),
            "`{written}` read back"
        );
    }
}

/// `Scaling → Audio` offers `AUDIO_SCALE_CHOICES` — shares of display room, not of a file's
/// own pixels — labelled through `document_scale_label` (the Document scales' wording), with
/// exactly one `(Default)` at `DEFAULT_AUDIO_SCALE`.
///
/// CONTRACT: every offered share round-trips `PreviewScale::as_str` ->
/// `PreviewScale::from_audio_str`, so a picked share survives a `config.ini` reload.
#[test]
fn every_offered_audio_scale_is_one_the_setting_keeps() {
    assert_eq!(
        AUDIO_SCALE_CHOICES.map(|scale| document_scale_label(scale, DEFAULT_AUDIO_SCALE)),
        [
            "25%".to_string(),
            "20%".to_string(),
            "15%".to_string(),
            "10% (Default)".to_string(),
            "7%".to_string(),
            "5%".to_string(),
        ]
    );

    let marked: Vec<PreviewScale> = AUDIO_SCALE_CHOICES
        .iter()
        .copied()
        .filter(|scale| document_scale_label(*scale, DEFAULT_AUDIO_SCALE).ends_with(" (Default)"))
        .collect();

    assert_eq!(
        marked,
        [DEFAULT_AUDIO_SCALE],
        "one share is the default at {DEFAULT_AUDIO_SCALE:?}"
    );

    for scale in AUDIO_SCALE_CHOICES {
        let written = scale.as_str();

        assert_eq!(
            PreviewScale::from_audio_str(&written),
            Some(scale),
            "`{written}` read back"
        );
    }
}

/// `FONT_SIZE_CHOICES` is listed largest first (`110%` between `125%` and `100%`) and every
/// size owns a distinct `ID_TRAY_FONT_*` id, so a click names exactly one percent
/// (`src/shell/tray/event_loop.rs` dispatches each id to `set_text_font_scale`).
#[test]
fn the_font_sizes_are_listed_largest_first() {
    assert!(
        FONT_SIZE_CHOICES
            .windows(2)
            .all(|pair| pair[0].0 > pair[1].0),
        "every size is smaller than the one above it: {FONT_SIZE_CHOICES:?}"
    );
    assert!(
        FONT_SIZE_CHOICES.contains(&(110, ID_TRAY_FONT_110)),
        "110% is offered"
    );

    for (index, (_, id)) in FONT_SIZE_CHOICES.iter().enumerate() {
        let above = &FONT_SIZE_CHOICES[..index];
        assert!(
            !above.iter().any(|(_, earlier)| earlier == id),
            "an id names one size and one only: {id}"
        );
    }
}

/// `ENGINE_IDLE_CHOICES` round-trips `EngineIdle::as_str` -> `EngineIdle::from_str`, so every
/// item the menu writes reads back and marks on the next open; `engine_idle_at` is a positional
/// index into that table (`None` at `len`, `Away` at `len - 1`).
#[test]
fn every_offered_idle_time_is_one_the_setting_keeps() {
    for idle in ENGINE_IDLE_CHOICES {
        assert_eq!(EngineIdle::from_str(&idle.as_str()), Some(idle), "{idle:?}");
    }

    assert_eq!(
        engine_idle_at(ENGINE_IDLE_CHOICES.len() as u16),
        None,
        "an id past the last item is not one the menu offered"
    );
    assert_eq!(
        engine_idle_at(ENGINE_IDLE_CHOICES.len() as u16 - 1),
        Some(EngineIdle::Away),
        "the bottom item is the one an engine nobody has given a time is kept by"
    );
}

/// `… TTL` row id = `ID_TRAY_*_IDLE_BASE + index` into `ENGINE_IDLE_CHOICES`;
/// `engine_idle_at(index)` resolves the same entry (`src/shell/tray/event_loop.rs` subtracts
/// the base), and `EngineIdle::Away` is the default for the four idle settings checked here.
#[test]
fn a_ttl_choice_is_one_the_setting_keeps() {
    for (index, idle) in ENGINE_IDLE_CHOICES.iter().enumerate() {
        assert_eq!(
            engine_idle_at(index as u16),
            Some(*idle),
            "the item at {index} sets the answer it lists"
        );
    }

    let config = crate::config::config::AppConfig::default();
    assert_eq!(config.video_engine_idle, EngineIdle::Away);
    assert_eq!(config.office_engine_idle, EngineIdle::Away);
    assert_eq!(config.webview_idle, EngineIdle::Away);
    assert_eq!(config.webview_pdf_idle, EngineIdle::Away);
}

/// `Engine → Video Engine` row ids: `ID_TRAY_VIDEO_ENGINE_BASE + index` over
/// `VIDEO_ENGINE_CHOICES`; `ID_TRAY_VIDEO_ENGINE_FALLBACK` is outside it, and the range is
/// disjoint from the idle-time and image-backdrop ranges.
///
/// CONTRACT: `VIDEO_ENGINE_CHOICES` covers all `VideoEngine`s; `video_engine_label` marks
/// `DEFAULT_VIDEO_ENGINE`; engine values round-trip `as_str`/`from_str`; defaults are
/// `DEFAULT_VIDEO_ENGINE` and `DEFAULT_VIDEO_ENGINE_FALLBACK` (true).
#[test]
fn the_video_engine_rows_are_ids_of_their_own() {
    let engines =
        ID_TRAY_VIDEO_ENGINE_BASE..ID_TRAY_VIDEO_ENGINE_BASE + VIDEO_ENGINE_CHOICES.len() as u16;

    assert!(
        !engines.contains(&ID_TRAY_VIDEO_ENGINE_FALLBACK),
        "the switch at the top of the submenu is not one of the engines below it"
    );

    for (base, len, what) in [
        (
            ID_TRAY_ENGINE_IDLE_BASE,
            ENGINE_IDLE_CHOICES.len() as u16,
            "an idle time",
        ),
        (
            ID_TRAY_IMAGE_BACKGROUND_BASE,
            BACKGROUND_CHOICES.len() as u16,
            "a backdrop",
        ),
    ] {
        let range = base..base + len;

        assert!(
            !range.contains(&ID_TRAY_VIDEO_ENGINE_FALLBACK)
                && !range.contains(&engines.start)
                && !engines.contains(&range.start),
            "the video rows and the range at {base} overlap, so a click on {what} is answered \
             as the other"
        );
    }

    assert_eq!(
        VIDEO_ENGINE_CHOICES.map(video_engine_label),
        [
            "Best (Default)".to_string(),
            "MPV".to_string(),
            "FFmpeg".to_string(),
            "Native".to_string(),
            "Native (FFmpeg above 3.2MP)".to_string(),
        ]
    );

    let marked: Vec<VideoEngine> = VIDEO_ENGINE_CHOICES
        .iter()
        .copied()
        .filter(|engine| video_engine_label(*engine).ends_with(" (Default)"))
        .collect();

    assert_eq!(
        marked,
        [DEFAULT_VIDEO_ENGINE],
        "the engine the setting starts at is the one the menu marks"
    );

    // CONTRACT: every `VIDEO_ENGINE_CHOICES` value round-trips `VideoEngine::as_str` -> `from_str`,
    // so the value a click writes reads back identically after a reload.
    for engine in VIDEO_ENGINE_CHOICES {
        let written = engine.as_str();

        assert_eq!(
            VideoEngine::from_str(written),
            Some(engine),
            "`{written}` read back"
        );
    }

    let defaults = crate::config::config::AppConfig::default();

    assert_eq!(
        defaults.video_engine, DEFAULT_VIDEO_ENGINE,
        "the best engine the machine has is the choice until the user makes one"
    );
    assert_eq!(
        defaults.video_engine_fallback, DEFAULT_VIDEO_ENGINE_FALLBACK,
        "a file the chosen engine cannot play is played by another one until that is turned off"
    );
    assert!(
        defaults.video_engine_fallback,
        "the app starts with the fallback on"
    );

    // Grey-out rule (`VideoEngine::installed`): `Best`/`Native` always; `Ffmpeg`/`Hybrid` need
    // `ffplay`; `Mpv` needs mpv (`src/formats/codecs.rs`).
    assert!(
        VideoEngine::Best.installed() && VideoEngine::Native.installed(),
        "the app's own answer and the engine Windows ships are never greyed"
    );
    assert_eq!(
        VideoEngine::Mpv.installed(),
        crate::formats::codecs::mpv_available(),
        "mpv's row is offered exactly where `mpv` is installed"
    );
    assert_eq!(
        VideoEngine::Ffmpeg.installed(),
        crate::formats::codecs::ffplay_available(),
        "FFmpeg's row is offered exactly where `ffplay` is installed"
    );
    assert_eq!(
        VideoEngine::Hybrid.installed(),
        crate::formats::codecs::ffplay_available(),
        "and the hybrid needs `ffplay` for the half of it that hands a film over"
    );
}

/// `menus::subtitles_label(engine, mpv_installed)`: `Subtitles (MPV)` for `VideoEngine::Mpv`, or
/// `Best` with mpv installed (mpv plays the film's tracks and sidecar itself);
/// `Subtitles (Expensive)` otherwise (app probes/copies tracks).
/// GOTCHA: keyed on the configured engine, not the hovered file (the tray never sees one);
/// `mpv_installed` is the only machine input.
#[test]
fn the_subtitles_row_is_named_for_the_engine_that_plays() {
    assert_eq!(
        [
            (VideoEngine::Mpv, false),
            (VideoEngine::Mpv, true),
            (VideoEngine::Best, true),
        ]
        .map(|(engine, mpv)| menus::subtitles_label(engine, mpv)),
        [
            "Subtitles (MPV)".to_string(),
            "Subtitles (MPV)".to_string(),
            "Subtitles (MPV)".to_string(),
        ],
        "the pick that reaches mpv is the row that names it"
    );

    assert_eq!(
        [
            (VideoEngine::Best, false),
            (VideoEngine::Ffmpeg, true),
            (VideoEngine::Native, true),
            (VideoEngine::Hybrid, true),
        ]
        .map(|(engine, mpv)| menus::subtitles_label(engine, mpv)),
        [
            "Subtitles (Expensive)".to_string(),
            "Subtitles (Expensive)".to_string(),
            "Subtitles (Expensive)".to_string(),
            "Subtitles (Expensive)".to_string(),
        ],
        "every other answer keeps the words the row has always carried"
    );
}

/// `submenus::video_path_items`: one row per detected install in discovery order (marked iff
/// `in_use` equals it), then the picker — `(…)` unless `chosen` is a path outside detection, in
/// which case the shortened path, marked iff `in_use` matches it.
#[test]
fn the_video_path_submenu_lists_the_installs_and_the_picker() {
    let first = PathBuf::from("program-files")
        .join("MPV Player")
        .join("mpv.exe");
    let second = PathBuf::from("a-long-root")
        .join("Program Files (x86)")
        .join("SVP 4")
        .join("mpv64")
        .join("mpv.exe");
    let installs = vec![first.clone(), second.clone()];

    assert_eq!(
        video_path_items(&installs, "", Some(first.as_path())),
        vec![
            (
                submenus::path_row_label(&first, submenus::OFFICE_LABEL_BUDGET),
                true
            ),
            (
                submenus::path_row_label(&second, submenus::OFFICE_LABEL_BUDGET),
                false
            ),
            ("(\u{2026})".to_string(), false),
        ],
        "one item per install, in the order found, and the picker last"
    );

    // Picked path outside `installs`: the picker shows it and carries the mark because `in_use`
    // resolves to it; no detected row is marked beside it (a portable copy is in use, not an install).
    let picked = PathBuf::from(r"C:\Tools\mpv\mpv.exe");
    let items = video_path_items(
        &installs,
        picked.to_str().expect("a picked path"),
        Some(picked.as_path()),
    );
    assert_eq!(
        items.last(),
        Some(&(
            submenus::path_row_label(&picked, submenus::OFFICE_LABEL_BUDGET),
            true
        )),
        "the picker carries the picked path, marked"
    );
    assert!(
        items[..2].iter().all(|(_, marked)| !marked),
        "and no detected row is marked beside it"
    );

    assert_eq!(
        video_path_items(&[], "", None),
        vec![("(\u{2026})".to_string(), false)]
    );
}

/// `Engine → Video Engine` rows: `Fallback` switch, separator, `Best`, `MPV`, `FFmpeg`, `Native`,
/// `Hybrid`; MPV/FFmpeg open path submenus (parent plain, never greyed), the rest are flat rows.
/// CONTRACT: radio bullet on the active flat row for a flat engine in force, else on the active
/// path row inside MPV/FFmpeg's submenu; never on a popup parent row and no flat row marked
/// while a popup engine is in force.
#[test]
fn the_video_engine_menu_opens_the_mpv_and_ffmpeg_path_submenus() {
    use submenus::{append_video_engine_menu, video_path_row_offset};
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuState, GetSubMenu, HMENU,
        MFS_CHECKED, MF_BYPOSITION,
    };

    fn checked(menu: HMENU, position: u32) -> bool {
        (unsafe { GetMenuState(menu, position, MF_BYPOSITION) } & MFS_CHECKED.0) != 0
    }

    // Default config: flat row `Best` (position 2) is bulleted; both popup engines (positions
    // 3, 4) open a submenu with at least a detected/`Not detected` row and the picker.
    let parent = unsafe { CreatePopupMenu().unwrap() };
    append_video_engine_menu(parent, &crate::config::config::AppConfig::default());
    let menu = unsafe { GetSubMenu(parent, 0) };

    assert_eq!(
        unsafe { GetMenuItemCount(menu) },
        7,
        "Fallback, a separator, Best, MPV, FFmpeg, Native and Hybrid"
    );
    for row in [3, 4] {
        let submenu = unsafe { GetSubMenu(menu, row) };
        assert!(!submenu.is_invalid(), "row {row} opens its path submenu");
        assert!(
            unsafe { GetMenuItemCount(submenu) } >= 2,
            "row {row}: a detected row (or `Not detected`) and the picker"
        );
    }
    assert!(
        checked(menu, 2),
        "`Best` is in force and carries the bullet"
    );
    assert!(!checked(menu, 5), "`Native` carries none");
    assert!(!checked(menu, 6), "`Hybrid` carries none");
    unsafe {
        let _ = DestroyMenu(parent);
    }

    // MPV in force with a picked `mpv_path` outside detection: no flat row (2, 5, 6) is bulleted;
    // MPV's submenu puts its bullet on the picker row and none on a detected row beside it.
    let picked = std::env::temp_dir().join("rust-hover-preview-mpv-picked.exe");
    std::fs::write(&picked, b"a program this test never runs").expect("a picked program");
    let config = crate::config::config::AppConfig {
        video_engine: VideoEngine::Mpv,
        mpv_path: picked.to_string_lossy().into_owned(),
        ..Default::default()
    };

    let parent = unsafe { CreatePopupMenu().unwrap() };
    append_video_engine_menu(parent, &config);
    let menu = unsafe { GetSubMenu(parent, 0) };

    assert!(
        !checked(menu, 2),
        "no flat row is marked under a popup engine"
    );
    assert!(
        !checked(menu, 5),
        "no flat row is marked under a popup engine"
    );
    assert!(
        !checked(menu, 6),
        "no flat row is marked under a popup engine"
    );

    let installs = crate::formats::codecs::mpv_installs().len();
    let picker = video_path_row_offset(installs, installs) as u32;
    let mpv_menu = unsafe { GetSubMenu(menu, 3) };
    assert!(
        checked(mpv_menu, picker),
        "the bullet sits on the picker row, the picked program being in use"
    );
    if installs > 0 {
        assert!(!checked(mpv_menu, 0), "and on no detected row beside it");
    }

    unsafe {
        let _ = DestroyMenu(parent);
    }
    let _ = std::fs::remove_file(&picked);
}

/// `submenus::path_row_label` shortens from the front past `budget` chars (UNIT: chars,
/// `OFFICE_LABEL_BUDGET = 52`) keeping whole trailing components under `…\`: executable + folder readable.
#[test]
fn video_path_labels_keep_the_tail_and_stay_in_the_budget() {
    let long = PathBuf::from("a-very-long-root-folder")
        .join("Program Files (x86)")
        .join("SVP 4")
        .join("mpv64")
        .join("mpv.exe");
    let items = video_path_items(&[long], "", None);
    let label = &items[0].0;

    assert_eq!(
        label, "\u{2026}\\Program Files (x86)\\SVP 4\\mpv64\\mpv.exe",
        "the shortened label keeps the whole trailing components under the house ellipsis"
    );
    assert!(
        label.chars().count() <= submenus::OFFICE_LABEL_BUDGET,
        "the label is kept inside the budget: {label}"
    );
}

/// `submenus::install_row`: no flight -> `(name, true)`; in-flight package -> `{name} — installing…`
/// and unpickable; every other row -> `(name, false)` (greyed, id 0). WHY one at a time: a
/// pickable row during a flight would spawn a second worker and prompt.
#[test]
fn the_install_rows_name_the_one_in_flight_and_offer_nothing_while_it_is() {
    assert_eq!(
        install_row("Calibre", "calibre.calibre", None),
        ("Calibre".to_string(), true),
        "with nothing installing, every row is the name the `Components` group lists and is pickable"
    );
    assert_eq!(
        install_row("Calibre", "calibre.calibre", Some("calibre.calibre")),
        ("Calibre \u{2014} installing\u{2026}".to_string(), false),
        "the engine being installed says so, and cannot be installed twice"
    );
    assert_eq!(
        install_row("PeaZip", "Giorgiotani.Peazip", Some("calibre.calibre")),
        ("PeaZip".to_string(), false),
        "and none of the others can be picked while that one is"
    );
}

/// Radio-group mark: the chosen row carries `MF_CHECKED | MF_RADIOCHECK` (the disc), every
/// other row neither bit (`timing_delay_menu` in `src/shell/tray/submenus.rs`).
/// WHY: the disc distinguishes a one-of-N group from a column of independent switches.
/// XREF: `submenus::MF_RADIOCHECK` (= the `MFT_RADIOCHECK` bit).
#[test]
fn a_group_of_picks_marks_its_answer_with_the_disc() {
    use windows::Win32::UI::WindowsAndMessaging::{GetMenuState, MF_BYCOMMAND, MF_CHECKED};

    let menu = timing_delay_menu(
        ID_TRAY_DELAY_BASE,
        TIMING_DELAY_CHOICES_MS[1],
        TIMING_DELAY_CHOICES_MS[0],
    )
    .expect("timing_delay_menu creates popup menu");

    let marked =
        unsafe { GetMenuState(menu.handle(), (ID_TRAY_DELAY_BASE + 1) as u32, MF_BYCOMMAND) };
    assert_eq!(
        marked & (MF_CHECKED.0 | MF_RADIOCHECK.0),
        MF_CHECKED.0 | MF_RADIOCHECK.0,
        "the delay the setting is on is checked, and it is marked with the disc"
    );

    let unmarked = unsafe { GetMenuState(menu.handle(), ID_TRAY_DELAY_BASE as u32, MF_BYCOMMAND) };
    assert_eq!(
        unmarked & (MF_CHECKED.0 | MF_RADIOCHECK.0),
        0,
        "and a delay the setting is not on carries no mark at all"
    );

    drop(menu);
}

/// `submenus::MenuGuard` ownership contract: an unattached guard destroys its `HMENU` on drop;
/// a successful `append_to` transfers ownership to the parent (`IsMenu` stays true for the child
/// while the parent lives, and dropping the parent destroys both).
#[test]
fn menu_guard_destroys_unowned_handle_and_transfers_on_append() {
    use super::submenus::MenuGuard;
    use windows::Win32::UI::WindowsAndMessaging::{GetMenuItemCount, IsMenu, MF_STRING};

    let unowned = MenuGuard::new().expect("popup menu created");
    let raw_unowned = unowned.handle();
    assert!(unsafe { IsMenu(raw_unowned).as_bool() });
    drop(unowned);
    assert!(
        !unsafe { IsMenu(raw_unowned).as_bool() },
        "unattached MenuGuard must destroy HMENU on drop"
    );

    let parent = MenuGuard::new().expect("parent menu created");
    let child = MenuGuard::new().expect("child menu created");
    let raw_child = child.handle();
    assert!(child.append_to(parent.handle(), MF_STRING, windows::core::w!("Sub")));
    assert!(
        unsafe { IsMenu(raw_child).as_bool() },
        "attached child HMENU remains alive under parent ownership"
    );
    assert_eq!(unsafe { GetMenuItemCount(parent.handle()) }, 1);

    let raw_parent = parent.handle();
    drop(parent);
    assert!(!unsafe { IsMenu(raw_parent).as_bool() });
    assert!(!unsafe { IsMenu(raw_child).as_bool() });
}

/// `ids::ALL_COMMAND_SPANS` invariant: >100 entries, every entry is a non-empty half-open range
/// `start..end` (`end > start`), and sorted ranges never overlap (`end <= next`).
#[test]
fn every_command_id_this_tray_hands_out_is_a_value_of_its_own() {
    let spans = ids::ALL_COMMAND_SPANS;
    assert!(
        spans.len() > 100,
        "expected >100 tray command entries, found {}",
        spans.len()
    );

    let mut ordered: Vec<(&str, u16, u16)> = spans.to_vec();
    ordered.sort_by_key(|(_, start, _)| *start);

    for (name, start, end) in &ordered {
        assert!(end > start, "`{name}` has empty range {start}..{end}");
    }
    for pair in ordered.windows(2) {
        let (name, start, end) = pair[0];
        let (other, next, next_end) = pair[1];
        assert!(
            end <= next,
            "`{name}` ({start}..{end}) overlaps `{other}` ({next}..{next_end})"
        );
    }
}

/// Source-scan tripwire over `src/shell/tray/event_loop.rs` (`include_str!`): every `_BASE`
/// entry in `ids::ALL_COMMAND_SPANS` has exactly one dispatch arm matching its declared width,
/// and no two spans overlap.
/// GOTCHA: parsed as text — arms must keep the `BASE..BASE + <width expr>` shape and `width_of`
/// hard-codes each table-name expression (unknown names panic). Also needs >= 40 range arms
/// and >= 60 single ids.
#[test]
fn every_range_the_tray_hands_out_resolves_and_no_two_share_an_id() {
    fn width_of(expression: &str) -> Option<u16> {
        let expression = expression.trim().trim_end_matches(')').trim();
        if let Some(table) = expression.strip_suffix(".len() as u16") {
            return Some(match table.trim() {
                "VIDEO_ENGINE_CHOICES" => VIDEO_ENGINE_CHOICES.len() as u16,
                "BACKGROUND_CHOICES" => BACKGROUND_CHOICES.len() as u16,
                "ZOOM_BACKGROUND_CHOICES" => ZOOM_BACKGROUND_CHOICES.len() as u16,
                "DDS_BACKGROUND_CHOICES" => DDS_BACKGROUND_CHOICES.len() as u16,
                "HTML_BACKGROUND_CHOICES" => HTML_BACKGROUND_CHOICES.len() as u16,
                "PIN_END_OF_FILE_CHOICES" => PIN_END_OF_FILE_CHOICES.len() as u16,
                "VOLUME_CHOICES" => VOLUME_CHOICES.len() as u16,
                "AUDIO_SEEK_CHOICES" => AUDIO_SEEK_CHOICES.len() as u16,
                "AVOID_CHOICES" => AVOID_CHOICES.len() as u16,
                "TIMING_DELAY_CHOICES_MS" => TIMING_DELAY_CHOICES_MS.len() as u16,
                "TICK_CHOICES_MS" => TICK_CHOICES_MS.len() as u16,
                "ENGINE_IDLE_CHOICES" => ENGINE_IDLE_CHOICES.len() as u16,
                "AFK_TIMER_CHOICES_SECS" => AFK_TIMER_CHOICES_SECS.len() as u16,
                "IMAGE_CACHE_SIZE_CHOICES_MB" => IMAGE_CACHE_SIZE_CHOICES_MB.len() as u16,
                "DISK_CACHE_SIZE_CHOICES_MB" => DISK_CACHE_SIZE_CHOICES_MB.len() as u16,
                "DECODE_BUDGET_CHOICES_GB" => ids::DECODE_BUDGET_CHOICES_GB.len() as u16,
                "ANIMATED_WEBP_BUDGET_CHOICES_MB" => {
                    ids::ANIMATED_WEBP_BUDGET_CHOICES_MB.len() as u16
                }
                "OTHERS_CACHE_SIZE_CHOICES_MB" => ids::OTHERS_CACHE_SIZE_CHOICES_MB.len() as u16,
                "OFFICE_FALLBACK_CHOICES" => ids::OFFICE_FALLBACK_CHOICES.len() as u16,
                "DOCUMENT_SCALE_CHOICES" => DOCUMENT_SCALE_CHOICES.len() as u16,
                "BITMAP_SCALE_CHOICES" => BITMAP_SCALE_CHOICES.len() as u16,
                "AUDIO_SCALE_CHOICES" => AUDIO_SCALE_CHOICES.len() as u16,
                "InfoPanelPosition::ALL" => InfoPanelPosition::ALL.len() as u16,
                "InfoPanelMode::ALL" => InfoPanelMode::ALL.len() as u16,
                "InfoPanelMode::VERTICAL" => InfoPanelMode::VERTICAL.len() as u16,
                _ => return None,
            });
        }

        match expression {
            "CODEC_COMMANDS" => Some(CODEC_COMMANDS),
            "INSTALL_COMMANDS" => Some(INSTALL_COMMANDS),
            "MPV_COMMANDS" => Some(MPV_COMMANDS),
            "FFMPEG_COMMANDS" => Some(ids::FFMPEG_COMMANDS),
            "(OFFICE_PATH_ENGINES.len() * OFFICE_PATH_ITEMS) as u16" => {
                Some((ids::OFFICE_PATH_ENGINES.len() * ids::OFFICE_PATH_ITEMS) as u16)
            }
            "(ART_CRAFT_ENGINES.len() * OFFICE_PATH_ITEMS) as u16" => {
                Some((ids::ART_CRAFT_ENGINES.len() * ids::OFFICE_PATH_ITEMS) as u16)
            }
            "MAX_TRAY_CUSTOM_THEMES as u16" | "MAX_TRAY_CUSTOM_THEMES" => {
                Some(ids::MAX_TRAY_CUSTOM_THEMES as u16)
            }
            "MAX_TRAY_LANGUAGES as u16" | "MAX_TRAY_LANGUAGES" => {
                Some(ids::MAX_TRAY_LANGUAGES as u16)
            }
            _ => None,
        }
    }

    let dispatch_source = include_str!("event_loop.rs");
    let spans = ids::ALL_COMMAND_SPANS;
    let span_of = |name: &str| spans.iter().find(|(other, ..)| *other == name).copied();

    let mut ranges: Vec<(&str, u16, u16)> = Vec::new();
    for arm in dispatch_source.split("cmd if").skip(1) {
        let Some((arm, _)) = arm.split_once(".contains(&cmd)") else {
            continue;
        };
        let names: Vec<&str> = arm
            .match_indices("ID_TRAY_")
            .map(|(at, _)| {
                let rest = &arm[at..];
                let end = rest
                    .find(|c: char| !(c.is_ascii_alphanumeric() || c == '_'))
                    .unwrap_or(rest.len());
                &rest[..end]
            })
            .collect();
        let base = *names
            .first()
            .unwrap_or_else(|| panic!("arm has no ID_TRAY_*: {}", arm.trim()));
        let (_, start, declared_end) = span_of(base)
            .unwrap_or_else(|| panic!("arm `{base}` missing from ids::ALL_COMMAND_SPANS"));

        let (_, expression) = arm
            .rsplit_once('+')
            .unwrap_or_else(|| panic!("arm `{base}` must use BASE..BASE + width: {}", arm.trim()));
        let width = width_of(expression)
            .unwrap_or_else(|| panic!("unknown range width `{}` for `{base}`", expression.trim()));
        assert_eq!(
            start + width,
            declared_end,
            "dispatch width for `{base}` ({width}) disagrees with ids.rs allocation ({})",
            declared_end - start
        );
        ranges.push((base, start, start + width));
    }

    let mut declared_bases: Vec<&str> = spans
        .iter()
        .map(|(name, ..)| *name)
        .filter(|name| name.ends_with("_BASE"))
        .collect();
    let mut armed: Vec<&str> = ranges.iter().map(|(name, ..)| *name).collect();
    declared_bases.sort_unstable();
    armed.sort_unstable();
    assert_eq!(
        declared_bases, armed,
        "declared _BASE ranges and event_loop dispatch arms must match 1:1"
    );

    let lone = spans
        .iter()
        .filter(|(name, ..)| !name.ends_with("_BASE"))
        .count();
    assert!(ranges.len() >= 40 && lone >= 60);

    let mut occupied: Vec<(u16, u16, &str)> = spans
        .iter()
        .map(|(name, start, end)| (*start, *end, *name))
        .collect();
    occupied.sort_unstable();
    for pair in occupied.windows(2) {
        let (start, end, name) = pair[0];
        let (next, next_end, other) = pair[1];
        assert!(
            end <= next,
            "`{name}` ({start}..{end}) overlaps `{other}` ({next}..{next_end})"
        );
    }
}

#[test]
fn populate_context_menu_uses_single_snapshot_consistently() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuState, GetMenuStringW, GetSubMenu,
        HMENU, MFS_CHECKED, MF_BYCOMMAND, MF_BYPOSITION,
    };

    fn submenu_named(menu: HMENU, label: &str) -> HMENU {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return unsafe { GetSubMenu(menu, position as i32) };
            }
        }
        panic!("the tray has a {label} submenu");
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    // Global CONFIG holds the opposite of every snapshot field asserted below.
    crate::config::commit_config(|cfg| {
        cfg.preview_enabled = false;
        cfg.pin_always_on_top = false;
        cfg.pin_always_on_top_affect_detached_window = false;
        cfg.pdf_full_mode = false;
    });

    let snap = crate::config::config::AppConfig {
        preview_enabled: true,
        pin_always_on_top: true,
        pin_always_on_top_affect_detached_window: true,
        pdf_full_mode: true,
        ..Default::default()
    };

    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });

    // Top-level `Enable Preview` (ID_TRAY_ENABLE) reads `snap` (true), not CONFIG (false).
    let enable_state = unsafe { GetMenuState(menu, ids::ID_TRAY_ENABLE as u32, MF_BYCOMMAND) };
    assert_ne!(
        enable_state & MFS_CHECKED.0,
        0,
        "menu must reflect snapshot preview_enabled=true rather than global CONFIG"
    );

    // `Pin Mode → Always on Top`: both `Enable` and `Shared Across Windows` read `snap`, not CONFIG.
    let pin_mode = submenu_named(menu, "Pin Mode");
    let always_on_top = submenu_named(pin_mode, "Always on Top");
    let pin_state = unsafe {
        GetMenuState(
            always_on_top,
            ids::ID_TRAY_PIN_ALWAYS_ON_TOP as u32,
            MF_BYCOMMAND,
        )
    };
    assert_ne!(
        pin_state & MFS_CHECKED.0,
        0,
        "the Enable row reflects snapshot pin_always_on_top=true rather than global CONFIG"
    );
    let affect_state = unsafe {
        GetMenuState(
            always_on_top,
            ids::ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW as u32,
            MF_BYCOMMAND,
        )
    };
    assert_ne!(
        affect_state & MFS_CHECKED.0,
        0,
        "Shared Across Windows reflects the snapshot too rather than global CONFIG"
    );
    let _ = unsafe { DestroyMenu(menu) };
}

/// `System (v<version>)` submenu, row by row: update checks, rule, machine rows (`Run at
/// Startup`, `Run as Administrator`, `Elevate Hand-Offs`), rule, look (`Language`, `Theme`),
/// rule, config rows (`Edit Config.ini`, `Reset to Recommended Settings…`, `Reset Extension
/// Lists…`) — exactly 13 rows.
/// CONTRACT: title-case labels (short prepositions lowercase, e.g. `Run as Administrator`);
/// separator after the update checks asserted.
#[test]
fn the_system_submenu_is_its_rows_in_the_order_and_the_case_they_are_drawn() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuState, GetMenuStringW, GetSubMenu,
        MFT_SEPARATOR, MF_BYPOSITION,
    };

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    let snap = crate::config::config::AppConfig::default();
    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });

    // `System (v<version>)` row: located by label prefix to grab its submenu.
    let mut system = None;
    for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
        let mut text = [0u16; 128];
        let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
        let label = String::from_utf16_lossy(&text[..written as usize]);
        if label.starts_with("System (v") {
            system = Some(unsafe { GetSubMenu(menu, position as i32) });
            break;
        }
    }
    let system = system.expect("the tray has a System submenu");

    // Rows in draw order, `None` = rule.
    let mut rows: Vec<Option<String>> = Vec::new();
    for position in 0..unsafe { GetMenuItemCount(system) } as u32 {
        // GOTCHA: Win32 has no `MFS_SEPARATOR`; a rule's bit is `MFT_SEPARATOR` (0x800), which
        // windows-rs exports as an item-type constant and `GetMenuState` also reports.
        let state = unsafe { GetMenuState(system, position, MF_BYPOSITION) };
        if state & MFT_SEPARATOR.0 != 0 {
            rows.push(None);
            continue;
        }
        let mut text = [0u16; 160];
        let written = unsafe { GetMenuStringW(system, position, Some(&mut text), MF_BYPOSITION) };
        rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
    }

    let label = |index: usize| rows.get(index).cloned().flatten();

    assert_eq!(label(0).as_deref(), Some("Check for Updates"));
    assert_eq!(label(1).as_deref(), Some("Silent Auto-Update"));
    assert_eq!(
        label(2),
        None,
        "a rule parts the update checks from the rows about the machine"
    );
    // `Run at Startup` comes from `startup::machine()` (not config), may carry a suffix (turned off
    // in Windows, task turned off in Windows, via Task Scheduler, elevated via Task Scheduler);
    // only the prefix is asserted.
    assert!(
        label(3)
            .as_deref()
            .is_some_and(|label| label.starts_with("Run at Startup")),
        "the startup row names the startup: {:?}",
        label(3)
    );
    assert_eq!(label(4).as_deref(), Some("Run as Administrator"));
    assert_eq!(label(5).as_deref(), Some("Elevate Hand-Offs (Warning)"));
    assert_eq!(label(6), None, "a rule parts the machine from the look");
    assert_eq!(
        label(7).as_deref(),
        Some("Language"),
        "the words come first: the row a user who cannot read this text is looking for"
    );
    assert_eq!(label(8).as_deref(), Some("Theme"));
    assert_eq!(
        label(9),
        None,
        "a rule parts the look from the configuration"
    );
    assert_eq!(label(10).as_deref(), Some("Edit Config.ini"));
    assert_eq!(
        label(11).as_deref(),
        Some("Reset to Recommended Settings\u{2026}")
    );
    assert_eq!(label(12).as_deref(), Some("Reset Extension Lists\u{2026}"));
    assert_eq!(
        rows.len(),
        13,
        "the submenu is these thirteen rows and nothing else"
    );

    let _ = unsafe { DestroyMenu(menu) };
}

/// `Engine` submenu row order: `Away Timer` (the clock bounding every `Until Away` item),
/// rule, `Video Engine`, `Office Engine`, rule, then the five TTL submenus (`Office Engine TTL`,
/// `WebView2 TTL`, `WebView2 PDF TTL`, `MPV TTL`, `F3D TTL`).
#[test]
fn the_engine_submenu_leads_with_the_away_timer_then_the_engines_then_the_ttls() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuStringW, GetSubMenu, MF_BYPOSITION,
    };

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    let snap = crate::config::config::AppConfig::default();
    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });

    let mut engine = None;
    for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
        let mut text = [0u16; 128];
        let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
        if String::from_utf16_lossy(&text[..written as usize]) == "Engine" {
            engine = Some(unsafe { GetSubMenu(menu, position as i32) });
            break;
        }
    }
    let engine = engine.expect("the tray has an Engine submenu");

    // Rows in draw order, `None` = rule; a rule is detected by `GetMenuStringW` returning 0
    // rather than by `GetMenuState` bits.
    let mut rows: Vec<Option<String>> = Vec::new();
    for position in 0..unsafe { GetMenuItemCount(engine) } as u32 {
        let mut text = [0u16; 160];
        let written = unsafe { GetMenuStringW(engine, position, Some(&mut text), MF_BYPOSITION) };
        if written == 0 {
            rows.push(None);
            continue;
        }
        rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
    }

    assert_eq!(
        rows,
        vec![
            Some("Away Timer".to_string()),
            None,
            Some("Video Engine".to_string()),
            Some("Office Engine".to_string()),
            None,
            Some("Office Engine TTL".to_string()),
            Some("WebView2 TTL".to_string()),
            Some("WebView2 PDF TTL".to_string()),
            Some("MPV TTL".to_string()),
            Some("F3D TTL".to_string()),
        ],
        "the timer, a rule, the engines, a rule, the TTLs"
    );

    let _ = unsafe { DestroyMenu(menu) };
}

/// `Pin Mode → Update Preview` rows in order: `Follow Selection` (`ID_TRAY_PIN_UPDATE`, label
/// from `submenus::pin_update_label`), rule, `Move to Top`, `On Hover`. Both rows below the rule
/// are greyed while `Follow Selection` is off (`src/shell/tray/menus.rs::populate_context_menu`).
#[test]
fn the_update_preview_submenu_leads_with_follow_selection_then_a_rule_then_its_two_rows() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuStringW, GetSubMenu, HMENU,
        MF_BYPOSITION,
    };

    // Submenu titled `label` at any position inside `menu`; `None` when absent.
    fn submenu_named(menu: HMENU, label: &str) -> Option<HMENU> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(unsafe { GetSubMenu(menu, position as i32) });
            }
        }
        None
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    let snap = crate::config::config::AppConfig::default();
    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });

    let pin_menu = submenu_named(menu, "Pin Mode").expect("the tray has a Pin Mode submenu");
    let update =
        submenu_named(pin_menu, "Update Preview").expect("Pin Mode has an Update Preview submenu");

    // Rows in draw order, `None` = rule (same technique as
    // `the_engine_submenu_leads_with_the_away_timer_then_the_engines_then_the_ttls`).
    let mut rows: Vec<Option<String>> = Vec::new();
    for position in 0..unsafe { GetMenuItemCount(update) } as u32 {
        let mut text = [0u16; 160];
        let written = unsafe { GetMenuStringW(update, position, Some(&mut text), MF_BYPOSITION) };
        if written == 0 {
            rows.push(None);
            continue;
        }
        rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
    }

    assert_eq!(
        rows,
        vec![
            Some("Follow Selection".to_string()),
            None,
            Some("Move to Top".to_string()),
            Some("On Hover".to_string()),
        ],
        "the switch, a rule, then the two rows it governs"
    );

    let _ = unsafe { DestroyMenu(menu) };
}

/// `Preview Settings → General` rows: Browse Dialogs, Everything, Q-Dir, rustyfiles, Arke, rule,
/// GPUI App. CONTRACT: defaults true/true/false (`DEFAULT_RUSTYFILES_PREVIEWS` /
/// `DEFAULT_ARKE_PREVIEWS` / `DEFAULT_GPUI_APP_PREVIEWS`); each named row has its own id.
#[test]
fn the_general_submenu_ends_with_rustyfiles_arke_a_rule_and_the_gpui_switch() {
    use crate::shell::tray::ids::{
        ID_TRAY_ARKE_PREVIEWS, ID_TRAY_GPUI_APP_PREVIEWS, ID_TRAY_RUSTYFILES_PREVIEWS,
    };
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuItemID, GetMenuState,
        GetMenuStringW, GetSubMenu, HMENU, MFS_CHECKED, MF_BYPOSITION,
    };

    fn submenu_named(menu: HMENU, label: &str) -> Option<HMENU> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(unsafe { GetSubMenu(menu, position as i32) });
            }
        }
        None
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    let snap = crate::config::config::AppConfig::default();
    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });

    let preview =
        submenu_named(menu, "Preview Settings").expect("the tray has a Preview Settings submenu");
    let general =
        submenu_named(preview, "General").expect("Preview Settings has a General submenu");

    let mut rows: Vec<Option<String>> = Vec::new();
    for position in 0..unsafe { GetMenuItemCount(general) } as u32 {
        let mut text = [0u16; 160];
        let written = unsafe { GetMenuStringW(general, position, Some(&mut text), MF_BYPOSITION) };
        if written == 0 {
            rows.push(None);
            continue;
        }
        rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
    }
    assert_eq!(
        rows,
        vec![
            Some("Enable in Browse Dialogs".to_string()),
            Some("Enable in Everything".to_string()),
            Some("Enable in Q-Dir".to_string()),
            Some("Enable in rustyfiles".to_string()),
            Some("Enable in Arke".to_string()),
            None,
            Some("Enable in GPUI App".to_string()),
        ],
        "the two named GPUI file managers, a rule, then the generic GPUI switch"
    );

    for (label, id, checked) in [
        ("Enable in rustyfiles", ID_TRAY_RUSTYFILES_PREVIEWS, true),
        ("Enable in Arke", ID_TRAY_ARKE_PREVIEWS, true),
        ("Enable in GPUI App", ID_TRAY_GPUI_APP_PREVIEWS, false),
    ] {
        let position = rows
            .iter()
            .position(|row| row.as_deref() == Some(label))
            .expect("the row is listed") as u32;
        assert_eq!(
            unsafe { GetMenuItemID(general, position as i32) },
            u32::from(id),
            "`{label}` carries its own command id"
        );
        let state = unsafe { GetMenuState(general, position, MF_BYPOSITION) };
        assert_eq!(
            state & MFS_CHECKED.0 != 0,
            checked,
            "`{label}` is checked exactly where the app starts"
        );
    }

    let _ = unsafe { DestroyMenu(menu) };
}

/// `Pin Mode → Always on Top` rows: `Enable` (`ID_TRAY_PIN_ALWAYS_ON_TOP`), rule,
/// `Shared Across Windows` (`ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW`); each tick is
/// drawn from its own `AppConfig` field across all four (enable, affect) combinations.
#[test]
fn the_pin_mode_always_on_top_submenu_holds_enable_and_affect_detached_window() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuItemID, GetMenuState,
        GetMenuStringW, GetSubMenu, HMENU, MF_BYPOSITION, MF_CHECKED, MF_SEPARATOR, MF_UNCHECKED,
    };

    fn submenu_named(menu: HMENU, label: &str) -> Option<HMENU> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(unsafe { GetSubMenu(menu, position as i32) });
            }
        }
        None
    }

    fn rows_of(menu: HMENU) -> Vec<Option<String>> {
        let mut rows = Vec::new();
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if written == 0 {
                rows.push(None);
                continue;
            }
            rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
        }
        rows
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    for (enable, affect) in [(true, false), (true, true), (false, false), (false, true)] {
        let snap = crate::config::config::AppConfig {
            pin_always_on_top: enable,
            pin_always_on_top_affect_detached_window: affect,
            ..crate::config::config::AppConfig::default()
        };
        let menu = unsafe { CreatePopupMenu().unwrap() };
        assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });
        let pin_menu = submenu_named(menu, "Pin Mode").expect("the tray has a Pin Mode submenu");
        let always_on_top = submenu_named(pin_menu, "Always on Top")
            .expect("Pin Mode has an Always on Top submenu");

        assert_eq!(
            rows_of(always_on_top),
            vec![
                Some("Enable".to_string()),
                None,
                Some("Shared Across Windows".to_string()),
            ],
            "the Enable switch, a rule, and Shared Across Windows"
        );
        assert_eq!(
            unsafe { GetMenuItemID(always_on_top, 0) },
            ids::ID_TRAY_PIN_ALWAYS_ON_TOP as u32,
            "the Enable row carries the pin's always-on-top id"
        );
        assert_eq!(
            unsafe { GetMenuItemID(always_on_top, 2) },
            ids::ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW as u32,
            "and Shared Across Windows an id of its own"
        );
        let separator = unsafe { GetMenuState(always_on_top, 1, MF_BYPOSITION) };
        assert_ne!(
            separator & MF_SEPARATOR.0,
            0,
            "a rule stands at index 1 between the two switches"
        );
        assert_eq!(
            unsafe { GetMenuState(always_on_top, 0, MF_BYPOSITION) } & MF_CHECKED.0,
            if enable { MF_CHECKED.0 } else { MF_UNCHECKED.0 },
            "Enable draws the setting's own tick ({enable})"
        );
        assert_eq!(
            unsafe { GetMenuState(always_on_top, 2, MF_BYPOSITION) } & MF_CHECKED.0,
            if affect { MF_CHECKED.0 } else { MF_UNCHECKED.0 },
            "and Shared Across Windows draws its own ({affect})"
        );
        let _ = unsafe { DestroyMenu(menu) };
    }
}

/// `Pin Mode → Shortcuts (<pin key>)` rows: `Global Mode`, `Explorer Only`, `In-Focus Only
/// (Default)` (radio trio), rule, `Prioritize Shortcuts`, `Affect Always On Top` (never greyed).
/// CONTRACT: defaults In-Focus Only bulleted, Prioritize off, Affect on; title built by
/// `submenus::pin_shortcuts_menu_label` from the pin key (as `Pin Mode Only` is).
#[test]
fn the_pin_mode_shortcuts_submenu_holds_its_switches() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuState, GetMenuStringW, GetSubMenu,
        HMENU, MF_BYPOSITION, MF_CHECKED, MF_GRAYED, MF_UNCHECKED,
    };

    fn submenu_named(menu: HMENU, label: &str) -> Option<HMENU> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(unsafe { GetSubMenu(menu, position as i32) });
            }
        }
        None
    }

    fn rows_of(menu: HMENU) -> Vec<Option<String>> {
        let mut rows = Vec::new();
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if written == 0 {
                rows.push(None);
                continue;
            }
            rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
        }
        rows
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    // Default snapshot: three mode radios with `In-Focus Only` bulleted, rule, `Prioritize
    // Shortcuts` unchecked, `Affect Always On Top` ticked and not greyed.
    let snap = crate::config::config::AppConfig::default();
    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });
    let pin_menu = submenu_named(menu, "Pin Mode").expect("the tray has a Pin Mode submenu");
    let shortcuts = submenu_named(pin_menu, "Shortcuts (Space, Mouse3)")
        .expect("Pin Mode has a Shortcuts submenu");
    assert_eq!(
        rows_of(shortcuts),
        vec![
            Some("Global Mode".to_string()),
            Some("Explorer Only".to_string()),
            Some("In-Focus Only (Default)".to_string()),
            None,
            Some("Prioritize Shortcuts".to_string()),
            Some("Affect Always On Top".to_string()),
        ],
        "the mode trio first, a rule, then Prioritize Shortcuts and Affect Always On Top"
    );
    let state = |position: u32| unsafe { GetMenuState(shortcuts, position, MF_BYPOSITION) };
    assert_eq!(
        state(0) & (MF_CHECKED.0 | MF_RADIOCHECK.0),
        MF_UNCHECKED.0,
        "`Global Mode` starts unticked as an empty bullet"
    );
    assert_eq!(
        state(1) & (MF_CHECKED.0 | MF_RADIOCHECK.0),
        MF_UNCHECKED.0,
        "`Explorer Only` starts unticked as an empty bullet"
    );
    assert_eq!(
        state(2) & (MF_CHECKED.0 | MF_RADIOCHECK.0),
        MF_CHECKED.0 | MF_RADIOCHECK.0,
        "`In-Focus Only` starts bulleted as the default mode"
    );
    assert_eq!(
        state(4) & MF_CHECKED.0,
        MF_UNCHECKED.0,
        "`Prioritize Shortcuts` starts unchecked"
    );
    assert_eq!(
        state(5) & MF_CHECKED.0,
        MF_CHECKED.0,
        "`Affect Always On Top` starts ticked"
    );
    assert_eq!(
        state(5) & MF_GRAYED.0,
        0,
        "and it is enabled for In-Focus Only too, not greyed"
    );
    let _ = unsafe { DestroyMenu(menu) };

    // `PinShortcutsMode::Global`: single bullet on `Global Mode` (row 0 radio-checked), rows 1-2
    // cleared, rows 4-5 ticked per snapshot, `Affect Always On Top` not greyed.
    let snap = crate::config::config::AppConfig {
        pin_shortcuts_mode: PinShortcutsMode::Global,
        pin_shortcuts_global_mode: true,
        pin_shortcuts_explorer_only: false,
        pin_shortcuts_global_mode_affect_always_on_top: true,
        pin_shortcuts_prioritize: true,
        ..crate::config::config::AppConfig::default()
    };
    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });
    let pin_menu = submenu_named(menu, "Pin Mode").expect("the tray has a Pin Mode submenu");
    let shortcuts = submenu_named(pin_menu, "Shortcuts (Space, Mouse3)")
        .expect("Pin Mode has a Shortcuts submenu");
    let state = |position: u32| unsafe { GetMenuState(shortcuts, position, MF_BYPOSITION) };
    for position in [0u32, 4, 5] {
        assert_eq!(
            state(position) & MF_CHECKED.0,
            MF_CHECKED.0,
            "the switch in force is ticked (position {position})"
        );
    }
    assert_eq!(
        state(0) & MF_RADIOCHECK.0,
        MF_RADIOCHECK.0,
        "`Global Mode` is bulleted while it is in force"
    );
    assert_eq!(
        state(1) & MF_CHECKED.0,
        MF_UNCHECKED.0,
        "`Explorer Only` is cleared when Global Mode is chosen"
    );
    assert_eq!(
        state(2) & MF_CHECKED.0,
        MF_UNCHECKED.0,
        "`In-Focus Only` is cleared when Global Mode is chosen"
    );
    assert_eq!(
        state(5) & MF_GRAYED.0,
        0,
        "`Affect Always On Top` stays enabled for Global Mode"
    );
    let _ = unsafe { DestroyMenu(menu) };

    // `Affect Always On Top` off with default `In-Focus Only`: unchecked and still not greyed.
    let snap = crate::config::config::AppConfig {
        pin_shortcuts_global_mode_affect_always_on_top: false,
        ..crate::config::config::AppConfig::default()
    };
    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });
    let pin_menu = submenu_named(menu, "Pin Mode").expect("the tray has a Pin Mode submenu");
    let shortcuts = submenu_named(pin_menu, "Shortcuts (Space, Mouse3)")
        .expect("Pin Mode has a Shortcuts submenu");
    let affect_state = unsafe { GetMenuState(shortcuts, 5, MF_BYPOSITION) };
    assert_eq!(
        affect_state & MF_CHECKED.0,
        MF_UNCHECKED.0,
        "`Affect Always On Top` draws its own stored tick"
    );
    assert_eq!(
        affect_state & MF_GRAYED.0,
        0,
        "and remains enabled under In-Focus Only"
    );
    let _ = unsafe { DestroyMenu(menu) };
}

/// `Pin Mode → Out of Focus` rows: `Nothing (Default)`, `Close`, rule, `Affect Always On Top`.
/// CONTRACT: `MF_CHECKED` marks the chosen `PinOutOfFocus`; `Affect Always On Top` draws its own
/// tick and is `MF_GRAYED` unless `Close` is chosen (`src/shell/tray/menus.rs`).
#[test]
fn the_pin_mode_out_of_focus_submenu_holds_its_two_answers() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuState, GetMenuStringW, GetSubMenu,
        HMENU, MF_BYPOSITION, MF_CHECKED, MF_GRAYED, MF_UNCHECKED,
    };

    fn submenu_named(menu: HMENU, label: &str) -> Option<HMENU> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(unsafe { GetSubMenu(menu, position as i32) });
            }
        }
        None
    }

    fn rows_of(menu: HMENU) -> Vec<Option<String>> {
        let mut rows = Vec::new();
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if written == 0 {
                rows.push(None);
                continue;
            }
            rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
        }
        rows
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    for (setting, affect) in [
        (PinOutOfFocus::Nothing, false),
        (PinOutOfFocus::Nothing, true),
        (PinOutOfFocus::Close, false),
        (PinOutOfFocus::Close, true),
    ] {
        let snap = crate::config::config::AppConfig {
            pin_out_of_focus: setting,
            pin_out_of_focus_affect_always_on_top: affect,
            ..crate::config::config::AppConfig::default()
        };
        let menu = unsafe { CreatePopupMenu().unwrap() };
        assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });
        let pin_menu = submenu_named(menu, "Pin Mode").expect("the tray has a Pin Mode submenu");
        let out_of_focus =
            submenu_named(pin_menu, "Out of Focus").expect("Pin Mode has an Out of Focus submenu");
        assert_eq!(
            rows_of(out_of_focus),
            vec![
                Some("Nothing (Default)".to_string()),
                Some("Close".to_string()),
                None,
                Some("Affect Always On Top".to_string()),
            ],
            "the two answers, a rule, and the always-on-top row under it"
        );
        for position in [0u32, 1] {
            let checked = setting
                == if position == 0 {
                    PinOutOfFocus::Nothing
                } else {
                    PinOutOfFocus::Close
                };
            assert_eq!(
                unsafe { GetMenuState(out_of_focus, position, MF_BYPOSITION) } & MF_CHECKED.0,
                if checked {
                    MF_CHECKED.0
                } else {
                    MF_UNCHECKED.0
                },
                "the answer in force is the one bulleted ({setting:?})"
            );
        }
        let affect_state = unsafe { GetMenuState(out_of_focus, 3, MF_BYPOSITION) };
        assert_eq!(
            affect_state & MF_CHECKED.0,
            if affect { MF_CHECKED.0 } else { MF_UNCHECKED.0 },
            "the always-on-top row draws its own setting"
        );
        assert_eq!(
            affect_state & MF_GRAYED.0,
            if setting == PinOutOfFocus::Close {
                0
            } else {
                MF_GRAYED.0
            },
            "`Affect Always On Top` is greyed unless Close is chosen ({setting:?})"
        );
        let _ = unsafe { DestroyMenu(menu) };
    }
}

/// `Preview Settings → Document → Pin Mode` rows: `Full Mode (Default)`, rule, `Get Focused
/// (Default)`, `Full Mode in Solo Pin Mode`; ids `ID_TRAY_PDF_FULL_MODE`, `ID_TRAY_PDF_AUTOFOCUS`,
/// `ID_TRAY_SOLO_PIN_MODE`; defaults ticked/ticked/unticked; Full Mode off greys rows 2-3 while
/// row 3 still draws its own setting.
#[test]
fn the_document_pin_mode_submenu_lists_full_mode_then_get_focused_and_full_mode_in_solo_pin_mode() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuItemID, GetMenuState,
        GetMenuStringW, GetSubMenu, HMENU, MF_BYPOSITION, MF_CHECKED, MF_GRAYED, MF_UNCHECKED,
    };

    fn submenu_named(menu: HMENU, label: &str) -> Option<HMENU> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(unsafe { GetSubMenu(menu, position as i32) });
            }
        }
        None
    }

    fn rows_of(menu: HMENU) -> Vec<Option<String>> {
        let mut rows = Vec::new();
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if written == 0 {
                rows.push(None);
                continue;
            }
            rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
        }
        rows
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    let menu_for = |snap: crate::config::config::AppConfig| {
        let menu = unsafe { CreatePopupMenu().unwrap() };
        assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });
        let preview_settings = submenu_named(menu, "Preview Settings")
            .expect("the tray has a Preview Settings submenu");
        let document = submenu_named(preview_settings, "Document")
            .expect("Preview Settings has a Document submenu");
        let pin_mode =
            submenu_named(document, "Pin Mode").expect("Document has a Pin Mode submenu");
        (menu, pin_mode)
    };

    // Default snapshot: rows `Full Mode (Default)`, rule, `Get Focused (Default)`, `Full Mode in
    // Solo Pin Mode`; ids PDF_FULL_MODE / PDF_AUTOFOCUS / SOLO_PIN_MODE; ticks on, on, off; rows
    // 2-3 not greyed.
    let (menu, pin_mode) = menu_for(crate::config::config::AppConfig::default());
    assert_eq!(
        rows_of(pin_mode),
        vec![
            Some("Full Mode (Default)".to_string()),
            None,
            Some("Get Focused (Default)".to_string()),
            Some("Full Mode in Solo Pin Mode".to_string()),
        ],
        "Full Mode, a rule, Get Focused, then Full Mode in Solo Pin Mode"
    );
    assert_eq!(
        unsafe { GetMenuItemID(pin_mode, 0) } as u16,
        ids::ID_TRAY_PDF_FULL_MODE
    );
    assert_eq!(
        unsafe { GetMenuItemID(pin_mode, 2) } as u16,
        ids::ID_TRAY_PDF_AUTOFOCUS
    );
    assert_eq!(
        unsafe { GetMenuItemID(pin_mode, 3) } as u16,
        ids::ID_TRAY_SOLO_PIN_MODE
    );
    let state = |position: u32| unsafe { GetMenuState(pin_mode, position, MF_BYPOSITION) };
    assert_eq!(
        state(0) & MF_CHECKED.0,
        MF_CHECKED.0,
        "Full Mode starts ticked"
    );
    assert_eq!(
        state(2) & MF_CHECKED.0,
        MF_CHECKED.0,
        "Get Focused starts ticked"
    );
    assert_eq!(
        state(3) & MF_CHECKED.0,
        MF_UNCHECKED.0,
        "Full Mode in Solo Pin Mode starts unticked"
    );
    assert_eq!(state(2) & MF_GRAYED.0, 0, "Get Focused is readable");
    assert_eq!(
        state(3) & MF_GRAYED.0,
        0,
        "and Full Mode in Solo Pin Mode is readable while Full Mode is on"
    );
    let _ = unsafe { DestroyMenu(menu) };

    // `pdf_full_mode = false` + `solo_pin_mode = true`: Full Mode unchecked; rows 2-3 greyed;
    // row 3 still draws its checked setting.
    let snap = crate::config::config::AppConfig {
        pdf_full_mode: false,
        solo_pin_mode: true,
        ..crate::config::config::AppConfig::default()
    };
    let (menu, pin_mode) = menu_for(snap);
    let state = |position: u32| unsafe { GetMenuState(pin_mode, position, MF_BYPOSITION) };
    assert_eq!(state(0) & MF_CHECKED.0, MF_UNCHECKED.0);
    for position in [2u32, 3] {
        assert_eq!(
            state(position) & MF_GRAYED.0,
            MF_GRAYED.0,
            "row {position} is greyed while Full Mode is off"
        );
    }
    assert_eq!(
        state(3) & MF_CHECKED.0,
        MF_CHECKED.0,
        "and Full Mode in Solo Pin Mode still draws its own setting"
    );
    let _ = unsafe { DestroyMenu(menu) };
}

/// Root order starts `Enable Preview`, `Pin Mode`, `Preview Mode`, `Preview Types`.
/// `Preview Mode` rows: four mode radios, rule, `Trigger Key (Alt)`, `Toggle Key (F7)`. The
/// toggle key row is greyed unless `PreviewMode::Both` stands (`toggle_key_target_in_effect`
/// forces the single gate outside Both; hover gate in `HoverPromotion`). Its submenu always
/// lists `Toggle Both Modes`, `Toggle Hover Preview Only (Default)`, `Toggle Pin Mode Only`.
#[test]
fn the_preview_mode_submenu_leads_with_its_four_modes_then_the_two_keys() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuState, GetMenuStringW, GetSubMenu,
        HMENU, MFS_GRAYED, MF_BYPOSITION,
    };

    fn submenu_named(menu: HMENU, label: &str) -> Option<HMENU> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(unsafe { GetSubMenu(menu, position as i32) });
            }
        }
        None
    }

    fn rows_of(menu: HMENU) -> Vec<Option<String>> {
        let mut rows = Vec::new();
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if written == 0 {
                rows.push(None);
                continue;
            }
            rows.push(Some(String::from_utf16_lossy(&text[..written as usize])));
        }
        rows
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    for (mode, toggle_greyed) in [
        (PreviewMode::Both, false),
        (PreviewMode::HoverPromotion, true),
        (PreviewMode::PinOnly, true),
        (PreviewMode::HoverOnly, true),
    ] {
        let snap = crate::config::config::AppConfig {
            preview_mode: mode,
            ..crate::config::config::AppConfig::default()
        };
        let menu = unsafe { CreatePopupMenu().unwrap() };
        assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });

        let root = rows_of(menu);
        assert_eq!(
            &root[..4],
            &[
                Some("Enable Preview (F7)".to_string()),
                Some("Pin Mode".to_string()),
                Some("Preview Mode".to_string()),
                Some("Preview Types".to_string()),
            ],
            "the root leads with the switch, the pin's own submenu, the mode, then Preview Types ({mode:?})"
        );

        let preview_mode_menu =
            submenu_named(menu, "Preview Mode").expect("the tray has a Preview Mode submenu");
        assert_eq!(
            rows_of(preview_mode_menu),
            vec![
                Some("Both Mode (Default)".to_string()),
                Some("Hover Preview + Promotion".to_string()),
                Some("Hover Preview Only".to_string()),
                Some("Pin Mode Only (Space, Mouse3)".to_string()),
                None,
                Some("Trigger Key (Alt)".to_string()),
                Some("Toggle Key (F7)".to_string()),
            ],
            "the four modes, a rule, then the two keys ({mode:?})"
        );

        let toggle_menu = submenu_named(preview_mode_menu, "Toggle Key (F7)")
            .expect("Preview Mode has a Toggle Key submenu");
        assert_eq!(
            rows_of(toggle_menu),
            vec![
                Some("Toggle Both Modes".to_string()),
                Some("Toggle Hover Preview Only (Default)".to_string()),
                Some("Toggle Pin Mode Only".to_string()),
            ],
            "what the key turns under the mode ({mode:?})"
        );

        let toggle_state = unsafe { GetMenuState(preview_mode_menu, 6, MF_BYPOSITION) };
        assert_eq!(
            toggle_state & MFS_GRAYED.0 != 0,
            toggle_greyed,
            "the toggle key's row is greyed exactly while a mode but Both stands ({mode:?})"
        );

        let _ = unsafe { DestroyMenu(menu) };
    }
}

/// `toggle_by_the_toggle_key` gate selection: `toggle_key_target_in_effect` uses the stored
/// target in `Both`, forces `HoverOnly` in `HoverOnly`/`HoverPromotion` and `PinOnly` in
/// `PinOnly`. Effective target `Both` sets both gates to `turn_on = !(preview_enabled &&
/// pin_enabled)`, resyncing a half-off pair to on; other targets flip their single gate.
#[test]
fn the_toggle_key_flips_the_gate_it_names_under_the_mode() {
    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    let flipped = |preview: bool, pin: bool, mode: PreviewMode, target: ToggleKeyTarget| {
        crate::config::commit_config(|config| {
            config.preview_enabled = preview;
            config.pin_enabled = pin;
            config.preview_mode = mode;
            config.toggle_key_target = target;
        });
        super::toggle_by_the_toggle_key();
        let snap = crate::config::snapshot();
        (snap.preview_enabled, snap.pin_enabled)
    };

    assert_eq!(
        flipped(true, true, PreviewMode::Both, ToggleKeyTarget::HoverOnly),
        (false, true),
        "in Both with a hover target, the hover gate alone turns off and the pin gate stands"
    );
    assert_eq!(
        flipped(true, true, PreviewMode::Both, ToggleKeyTarget::Both),
        (false, false),
        "in Both with both named and both on, both gates turn off together"
    );
    assert_eq!(
        flipped(false, true, PreviewMode::Both, ToggleKeyTarget::Both),
        (true, true),
        "and with either gate off, a both press turns both back on rather than flipping each: \
         the gates cannot stay anti-phased, pin off by an earlier pin-only press included"
    );
    assert_eq!(
        flipped(true, false, PreviewMode::Both, ToggleKeyTarget::Both),
        (true, true),
        "the pin gate off alone is the same resync, not a hover turned off to pay for it"
    );
    assert_eq!(
        flipped(false, true, PreviewMode::Both, ToggleKeyTarget::PinOnly),
        (false, false),
        "in Both with a pin target, the pin gate alone turns"
    );
    assert_eq!(
        flipped(true, true, PreviewMode::PinOnly, ToggleKeyTarget::Both),
        (true, false),
        "in solo pin the key turns the pin gate, whatever target is still named"
    );
    assert_eq!(
        flipped(true, true, PreviewMode::HoverOnly, ToggleKeyTarget::PinOnly),
        (false, true),
        "in solo hover the key turns the hover gate, whatever target is still named"
    );
    assert_eq!(
        flipped(
            true,
            true,
            PreviewMode::HoverPromotion,
            ToggleKeyTarget::PinOnly
        ),
        (false, true),
        "in hover + promotion the key turns the hover gate, whatever target is still named: \
         the pin gate stands, so a pin already up stands through it, but with no hover to \
         raise there is nothing left anywhere for the pin key to promote"
    );
    assert_eq!(
        flipped(
            false,
            true,
            PreviewMode::HoverPromotion,
            ToggleKeyTarget::Both
        ),
        (true, true),
        "and the same press turns the hover gate back on, the pin gate standing throughout"
    );
}

/// `AppConfig::toggle_key_switch_is_on()` changes on every `toggle_by_the_toggle_key()` press
/// across all modes/targets/gate states: the same rule drives the tray checkmark and the
/// toggle's negation (`Both` = `preview && pin`, `HoverOnly` = `preview`, `PinOnly` = `pin`).
#[test]
fn every_press_of_the_toggle_key_flips_the_switch_it_shows() {
    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    for mode in [
        PreviewMode::Both,
        PreviewMode::HoverOnly,
        PreviewMode::HoverPromotion,
        PreviewMode::PinOnly,
    ] {
        for target in [
            ToggleKeyTarget::HoverOnly,
            ToggleKeyTarget::Both,
            ToggleKeyTarget::PinOnly,
        ] {
            for preview_enabled in [false, true] {
                for pin_enabled in [false, true] {
                    crate::config::commit_config(|config| {
                        config.preview_mode = mode;
                        config.toggle_key_target = target;
                        config.preview_enabled = preview_enabled;
                        config.pin_enabled = pin_enabled;
                    });
                    let before = crate::config::snapshot().toggle_key_switch_is_on();
                    super::toggle_by_the_toggle_key();
                    let after = crate::config::snapshot().toggle_key_switch_is_on();
                    assert_ne!(
                        before, after,
                        "the switch flips under {mode:?}/{target:?} with preview={preview_enabled} \
                         pin={pin_enabled}"
                    );
                }
            }
        }
    }
}

/// `set_preview_mode` resets both toggle gates: `preview_enabled = true` and
/// `pin_enabled = true` alongside `preview_mode`, so a gate turned off under the old mode cannot
/// silently disable half of the new mode.
#[test]
fn changing_the_mode_turns_both_toggle_gates_back_on() {
    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    crate::config::commit_config(|config| {
        config.preview_enabled = false;
        config.pin_enabled = false;
        config.preview_mode = PreviewMode::PinOnly;
    });
    super::commands::set_preview_mode(PreviewMode::Both);

    let snap = crate::config::snapshot();
    assert_eq!(snap.preview_mode, PreviewMode::Both);
    assert!(
        snap.preview_enabled && snap.pin_enabled,
        "both gates stand again: {} {}",
        snap.preview_enabled,
        snap.pin_enabled
    );
    assert!(snap.hover_gate_allows() && snap.pin_gate_allows());
}

/// Repair of the stranded pin gate: `Both` + target `HoverOnly` + `pin_enabled == false`
/// (`AppConfig::pin_gate_is_stranded`) leaves no key press or row able to turn the pin gate on.
/// `set_toggle_key_target(HoverOnly)` -> `repair_stranded_pin_gate` restores `pin_enabled = true`
/// (leaving `preview_enabled` alone) and runs `key_input::refresh()` to rebind the pin key.
#[test]
fn choosing_the_hover_only_target_restores_a_stranded_pin_gate() {
    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    crate::config::commit_config(|config| {
        config.preview_mode = PreviewMode::Both;
        config.toggle_key_target = ToggleKeyTarget::Both;
        config.preview_enabled = false;
        config.pin_enabled = false;
    });
    super::commands::set_toggle_key_target(ToggleKeyTarget::HoverOnly);
    let snap = crate::config::snapshot();
    assert_eq!(snap.toggle_key_target, ToggleKeyTarget::HoverOnly);
    assert!(
        snap.pin_enabled,
        "the pin gate is restored, so the pin key is watched again"
    );
    assert!(
        !snap.preview_enabled,
        "and the hover gate keeps the state it had"
    );
    assert!(snap.pin_gate_allows() && snap.cold_pin_gate_allows());

    // PinOnly target does not repair the hover gate: `repair_stranded_pin_gate` only covers
    // `Both + HoverOnly + !pin_enabled`; a false `preview_enabled` stays false here and is still
    // flippable once a target or mode whose switch includes the hover gate is chosen.
    crate::config::commit_config(|config| {
        config.preview_mode = PreviewMode::Both;
        config.toggle_key_target = ToggleKeyTarget::HoverOnly;
        config.preview_enabled = false;
        config.pin_enabled = true;
    });
    super::commands::set_toggle_key_target(ToggleKeyTarget::PinOnly);
    let snap = crate::config::snapshot();
    assert!(
        !snap.preview_enabled && snap.pin_enabled,
        "a target that turns the pin gate leaves the hover gate alone: {} {}",
        snap.preview_enabled,
        snap.pin_enabled
    );
}

/// `menus::populate_context_menu` draws `ID_TRAY_ENABLE` from `AppConfig::toggle_key_switch_is_on()`
/// in every mode/target, not raw `preview_enabled` (rule: `Both` = AND of both gates, `HoverOnly`
/// = hover gate, `PinOnly` = pin gate; target forced by `toggle_key_target_in_effect`).
#[test]
fn the_enable_preview_row_follows_the_switch_the_toggle_key_turns() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuState, MFS_CHECKED, MF_BYCOMMAND,
    };

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    let checked = |snap: crate::config::config::AppConfig| -> bool {
        let menu = unsafe { CreatePopupMenu().unwrap() };
        assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });
        let state = unsafe { GetMenuState(menu, ids::ID_TRAY_ENABLE as u32, MF_BYCOMMAND) };
        let _ = unsafe { DestroyMenu(menu) };
        state & MFS_CHECKED.0 != 0
    };
    let both = |preview_enabled, pin_enabled, toggle_key_target| crate::config::config::AppConfig {
        preview_mode: PreviewMode::Both,
        toggle_key_target,
        preview_enabled,
        pin_enabled,
        ..Default::default()
    };

    assert!(checked(both(true, true, ToggleKeyTarget::Both)));
    assert!(
        !checked(both(true, false, ToggleKeyTarget::Both)),
        "Both is one switch over the pair: either gate off reads as off"
    );
    assert!(
        checked(both(false, true, ToggleKeyTarget::PinOnly)),
        "a pin-only target checks the pin gate, not the hover gate"
    );
    assert!(!checked(both(true, false, ToggleKeyTarget::PinOnly)));
    assert!(checked(both(true, false, ToggleKeyTarget::HoverOnly)));
    assert!(!checked(both(false, true, ToggleKeyTarget::HoverOnly)));

    let solo = |preview_mode, preview_enabled, pin_enabled| crate::config::config::AppConfig {
        preview_mode,
        preview_enabled,
        pin_enabled,
        ..Default::default()
    };
    assert!(
        checked(solo(PreviewMode::PinOnly, false, true)),
        "solo pin mode checks the gate its key turns"
    );
    assert!(!checked(solo(PreviewMode::PinOnly, true, false)));
    assert!(checked(solo(PreviewMode::HoverOnly, true, false)));
    assert!(!checked(solo(PreviewMode::HoverPromotion, false, true)));
}

#[test]
fn toggle_pdf_full_mode_publishes_the_setting_and_closes_no_standing_pin() {
    use crate::app::seam::{self, PreviewMessage};
    use std::sync::mpsc::channel;

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    crate::config::commit_config(|cfg| {
        cfg.pdf_full_mode = true;
    });

    let (tx, rx) = channel();
    let prev_sender = seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner())
        .replace(tx);
    let gen_before = seam::config_generation();

    commands::toggle_pdf_full_mode();

    let gen_after = seam::config_generation();
    *seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner()) = prev_sender;

    assert!(gen_after > gen_before);
    assert!(
        !crate::config::snapshot().pdf_full_mode,
        "the row turned the setting over"
    );
    let msgs: Vec<PreviewMessage> = rx.try_iter().collect();
    assert!(
        msgs.iter()
            .any(|m| matches!(m, PreviewMessage::ConfigChanged)),
        "ConfigChanged must be sent so the next take-up reads the new value"
    );
    assert!(
        msgs.iter()
            .all(|m| matches!(m, PreviewMessage::ConfigChanged | PreviewMessage::Refresh)),
        "and nothing beside the reload and the repaint is sent: no standing pin is touched"
    );

    // Turning it back on takes the same path: ConfigChanged + Refresh only, no pin closed.
    let (tx, rx) = channel();
    let prev_sender = seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner())
        .replace(tx);
    commands::toggle_pdf_full_mode();
    *seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner()) = prev_sender;
    assert!(crate::config::snapshot().pdf_full_mode);
    let msgs: Vec<PreviewMessage> = rx.try_iter().collect();
    assert!(
        msgs.iter()
            .any(|m| matches!(m, PreviewMessage::ConfigChanged)),
        "ConfigChanged must be sent when the row turns back on too"
    );
    assert!(
        msgs.iter()
            .all(|m| matches!(m, PreviewMessage::ConfigChanged | PreviewMessage::Refresh)),
        "and no standing pin is touched turning it back on either"
    );
}

/// `Preview Settings → Document → Pin Mode → Full Mode in Solo Pin Mode` toggles
/// `config.solo_pin_mode` -> `ConfigChanged` then `Refresh` only (as `toggle_pdf_full_mode`); no pin closed.
#[test]
fn toggle_solo_pin_mode_publishes_the_setting_and_closes_no_standing_pin() {
    use crate::app::seam::{self, PreviewMessage};
    use std::sync::mpsc::channel;

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    crate::config::commit_config(|cfg| {
        cfg.solo_pin_mode = false;
    });

    let (tx, rx) = channel();
    let prev_sender = seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner())
        .replace(tx);
    let gen_before = seam::config_generation();

    commands::toggle_solo_pin_mode();

    let gen_after = seam::config_generation();
    *seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner()) = prev_sender;

    assert!(gen_after > gen_before);
    assert!(
        crate::config::snapshot().solo_pin_mode,
        "the row turned the setting over"
    );
    let msgs: Vec<PreviewMessage> = rx.try_iter().collect();
    assert!(
        msgs.iter()
            .any(|m| matches!(m, PreviewMessage::ConfigChanged)),
        "ConfigChanged must be sent so the next take-up reads the new value"
    );
    assert!(
        msgs.iter()
            .all(|m| matches!(m, PreviewMessage::ConfigChanged | PreviewMessage::Refresh)),
        "and nothing beside the reload and the repaint is sent: no standing pin is touched"
    );

    let (tx, rx) = channel();
    let prev_sender = seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner())
        .replace(tx);
    commands::toggle_solo_pin_mode();
    *seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner()) = prev_sender;
    assert!(!crate::config::snapshot().solo_pin_mode);
    let msgs: Vec<PreviewMessage> = rx.try_iter().collect();
    assert!(
        msgs.iter()
            .any(|m| matches!(m, PreviewMessage::ConfigChanged)),
        "ConfigChanged must be sent when the row turns back off too"
    );
    assert!(
        msgs.iter()
            .all(|m| matches!(m, PreviewMessage::ConfigChanged | PreviewMessage::Refresh)),
        "and no standing pin is touched turning it back off either"
    );
}

#[test]
fn custom_preview_submenu_is_directly_below_components_with_enable_and_edit() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuItemID, GetMenuState,
        GetMenuStringW, GetSubMenu, HMENU, MFS_CHECKED, MF_BYPOSITION,
    };

    unsafe fn menu_label(menu: HMENU, pos: u32) -> String {
        let mut buf = [0u16; 128];
        let len = GetMenuStringW(menu, pos, Some(&mut buf), MF_BYPOSITION) as usize;
        String::from_utf16_lossy(&buf[..len])
    }

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    for enabled in [true, false] {
        let snap = crate::config::config::AppConfig {
            custom_preview_enabled: enabled,
            ..Default::default()
        };
        let menu = unsafe { CreatePopupMenu().unwrap() };
        assert!(unsafe { menus::populate_context_menu(menu, &snap).is_some() });

        let count = unsafe { GetMenuItemCount(menu) };
        let labels: Vec<String> = (0..count as u32)
            .map(|i| unsafe { menu_label(menu, i) })
            .collect();

        let comp_idx = labels
            .iter()
            .position(|l| l == "Components")
            .expect("Components submenu present");
        let custom_idx = labels
            .iter()
            .position(|l| l == "Custom Preview")
            .expect("Custom Preview submenu present at root");
        assert_eq!(
            custom_idx,
            comp_idx + 1,
            "Custom Preview must sit directly below Components"
        );

        let sub = unsafe { GetSubMenu(menu, custom_idx as i32) };
        assert!(!sub.0.is_null(), "Custom Preview must be a submenu");
        assert_eq!(unsafe { GetMenuItemCount(sub) }, 2);
        assert_eq!(unsafe { menu_label(sub, 0) }, "Enable");
        assert_eq!(
            unsafe { GetMenuItemID(sub, 0) },
            ids::ID_TRAY_CUSTOM_PREVIEW_ENABLE as u32
        );
        let enable_checked = (unsafe { GetMenuState(sub, 0, MF_BYPOSITION) } & MFS_CHECKED.0) != 0;
        assert_eq!(enable_checked, enabled);

        assert_eq!(unsafe { menu_label(sub, 1) }, "Edit");
        assert_eq!(
            unsafe { GetMenuItemID(sub, 1) },
            ids::ID_TRAY_CUSTOM_PREVIEW_EDIT as u32
        );

        let ps_idx = labels
            .iter()
            .position(|l| l == "Preview Settings")
            .expect("Preview Settings submenu present");
        let ps_sub = unsafe { GetSubMenu(menu, ps_idx as i32) };
        let ps_count = unsafe { GetMenuItemCount(ps_sub) };
        let ps_labels: Vec<String> = (0..ps_count as u32)
            .map(|i| unsafe { menu_label(ps_sub, i) })
            .collect();
        assert!(
            !ps_labels.iter().any(|l| l == "Custom Preview"),
            "Custom Preview must be removed from Preview Settings"
        );

        let _ = unsafe { DestroyMenu(menu) };
    }
}

#[test]
fn toggle_custom_preview_enabled_flips_config_and_sends_refresh() {
    use crate::app::seam::{self, PreviewMessage};
    use std::sync::mpsc::channel;

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    crate::config::commit_config(|cfg| {
        cfg.custom_preview_enabled = true;
    });

    let (tx, rx) = channel();
    let prev_sender = seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner())
        .replace(tx);

    commands::toggle_custom_preview_enabled();

    *seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner()) = prev_sender;

    assert!(!crate::config::snapshot().custom_preview_enabled);
    let msgs: Vec<PreviewMessage> = rx.try_iter().collect();
    assert!(msgs
        .iter()
        .any(|m| matches!(m, PreviewMessage::ConfigChanged)));
    assert!(msgs.iter().any(|m| matches!(m, PreviewMessage::Refresh)));
}

/// `set_office_engine_path` (detected and picker rows of a path-carrying engine): `None` clears
/// the manual path to `""` (detected program used); `Some(path)` writes it verbatim; both set
/// `office_engine = engine` and send `PreviewMessage::StopEngines`.
#[test]
fn a_pointed_at_office_program_is_written_and_cleared() {
    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();

    let picked = PathBuf::from(r"C:\Tools\wordcraft-cli.exe");
    commands::set_office_engine_path(OfficeEngine::WordCraft, Some(&picked));

    {
        let config = crate::CONFIG
            .lock()
            .unwrap_or_else(|held| held.into_inner());
        assert_eq!(config.office_engine, OfficeEngine::WordCraft);
        assert_eq!(config.wordcraft_path, picked.to_string_lossy());
    }

    commands::set_office_engine_path(OfficeEngine::WordCraft, None);

    {
        let config = crate::CONFIG
            .lock()
            .unwrap_or_else(|held| held.into_inner());
        assert!(
            config.wordcraft_path.is_empty(),
            "the default row clears the pointed-at path"
        );
    }

    let libre_picked = PathBuf::from(r"C:\Tools\LibreOffice\program\soffice.exe");
    commands::set_office_engine_path(OfficeEngine::LibreOffice, Some(&libre_picked));

    {
        let config = crate::CONFIG
            .lock()
            .unwrap_or_else(|held| held.into_inner());
        assert_eq!(config.office_engine, OfficeEngine::LibreOffice);
        assert_eq!(config.libreoffice_path, libre_picked.to_string_lossy());
    }

    commands::set_office_engine_path(OfficeEngine::LibreOffice, None);

    let config = crate::CONFIG
        .lock()
        .unwrap_or_else(|held| held.into_inner());
    assert!(
        config.libreoffice_path.is_empty(),
        "the default row clears the pointed-at path"
    );
}

/// `Engine → Office Engine` submenu rows: `Microsoft Office`, `LibreOffice`, `ONLYOFFICE`,
/// `ArtCraft`, separator, `Fallback`. `LibreOffice`/`ONLYOFFICE` each open a two-row path
/// submenu (`OFFICE_PATH_ITEMS`); `ArtCraft` opens `Enabled`, separator, then one two-row path
/// submenu per `ART_CRAFT_ENGINES` member; `Fallback` lists every `OFFICE_FALLBACK_CHOICES`.
#[test]
fn the_office_engine_menu_lists_the_four_engines_then_fallback() {
    use crate::shell::tray::ids::{OFFICE_FALLBACK_CHOICES, OFFICE_PATH_ITEMS};
    use submenus::append_office_engine_menu;
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetSubMenu,
    };

    let parent = unsafe { CreatePopupMenu().unwrap() };
    append_office_engine_menu(parent, &crate::config::config::AppConfig::default());

    let menu = unsafe { GetSubMenu(parent, 0) };
    assert_eq!(
        unsafe { GetMenuItemCount(menu) },
        6,
        "Microsoft Office, LibreOffice, ONLYOFFICE, ArtCraft, a separator and Fallback"
    );

    for row in 1..=2 {
        let submenu = unsafe { GetSubMenu(menu, row) };
        assert!(
            !submenu.is_invalid(),
            "a path-carrying engine row opens its path submenu"
        );
        assert_eq!(
            unsafe { GetMenuItemCount(submenu) },
            OFFICE_PATH_ITEMS as i32,
            "the detected program and the picker"
        );
    }

    let artcraft = unsafe { GetSubMenu(menu, 3) };
    assert!(
        !artcraft.is_invalid(),
        "the ArtCraft row opens the trio's submenu"
    );
    assert_eq!(
        unsafe { GetMenuItemCount(artcraft) },
        5,
        "Enabled, a separator, and one path submenu per trio member"
    );
    for row in 2..=4 {
        let submenu = unsafe { GetSubMenu(artcraft, row) };
        assert_eq!(
            unsafe { GetMenuItemCount(submenu) },
            OFFICE_PATH_ITEMS as i32,
            "each member: the detected program and the picker"
        );
    }

    let fallback = unsafe { GetSubMenu(menu, 5) };
    assert_eq!(
        unsafe { GetMenuItemCount(fallback) },
        OFFICE_FALLBACK_CHOICES.len() as i32,
        "every fallback is listed"
    );

    unsafe {
        let _ = DestroyMenu(parent);
    }
}

/// `append_office_engine_menu` grey-out wiring (host-dependent: expected values from
/// `installed_in` / `detected_program`): `Microsoft Office` flat row and `ArtCraft` `Enabled` row
/// greyed iff their engine is not installed; `OFFICE_PATH_ENGINES`/`ART_CRAFT_ENGINES` detected
/// rows greyed iff nothing detected; picker rows never greyed; named fallback row greyed iff its
/// engine is not installed (`Best` never).
/// WHY pickers stay enabled: pointing at an existing program gives an undetected engine one to
/// run (`src/shell/tray/submenus.rs::append_office_path_menu`).
#[test]
fn an_office_engine_row_is_greyed_where_the_engine_is_not_here() {
    use crate::shell::tray::ids::{OFFICE_FALLBACK_CHOICES, OFFICE_PATH_ENGINES};
    use submenus::append_office_engine_menu;
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuState, GetSubMenu, HMENU,
        MFS_GRAYED, MF_BYPOSITION,
    };

    fn greyed(menu: HMENU, position: u32) -> bool {
        (unsafe { GetMenuState(menu, position, MF_BYPOSITION) } & MFS_GRAYED.0) != 0
    }

    let config = crate::config::config::AppConfig::default();
    let parent = unsafe { CreatePopupMenu().unwrap() };
    append_office_engine_menu(parent, &config);
    let menu = unsafe { GetSubMenu(parent, 0) };

    assert_eq!(
        greyed(menu, 0),
        !crate::config::config::OfficeEngine::MicrosoftOffice.installed_in(&config),
        "the Microsoft Office row is greyed exactly where no Office application is registered"
    );

    for (index, engine) in OFFICE_PATH_ENGINES.iter().enumerate() {
        let submenu = unsafe { GetSubMenu(menu, 1 + index as i32) };
        assert_eq!(
            unsafe { GetMenuItemCount(submenu) },
            2,
            "the detected program and the picker"
        );

        let detected = match engine {
            crate::config::config::OfficeEngine::LibreOffice => {
                crate::engines::libreoffice_render::detected_program()
            }
            other => crate::engines::cli_office_render::detected_program(*other),
        };
        assert_eq!(
            greyed(submenu, 0),
            detected.is_none(),
            "{}: the detected row is greyed exactly where nothing was detected",
            engine.label()
        );
        assert!(
            !greyed(submenu, 1),
            "{}: the picker row is never greyed, so a program can always be pointed at",
            engine.label()
        );
    }

    let artcraft = unsafe { GetSubMenu(menu, 3) };
    assert_eq!(
        greyed(artcraft, 0),
        !crate::config::config::OfficeEngine::ArtCraft.installed_in(&config),
        "Enabled is greyed exactly where no trio program is here to run"
    );
    for (index, engine) in crate::shell::tray::ids::ART_CRAFT_ENGINES
        .iter()
        .enumerate()
    {
        let submenu = unsafe { GetSubMenu(artcraft, 2 + index as i32) };
        let detected = crate::engines::cli_office_render::detected_program(*engine);
        assert_eq!(
            greyed(submenu, 0),
            detected.is_none(),
            "{}: the detected row is greyed exactly where nothing was detected",
            engine.label()
        );
        assert!(
            !greyed(submenu, 1),
            "{}: the picker row is never greyed, so a program can always be pointed at",
            engine.label()
        );
    }

    let fallback = unsafe { GetSubMenu(menu, 5) };
    for (index, choice) in OFFICE_FALLBACK_CHOICES.iter().enumerate() {
        let expected = choice
            .engine()
            .is_some_and(|engine| !engine.installed_in(&config));
        assert_eq!(
            greyed(fallback, index as u32),
            expected,
            "{}: a named fallback is greyed exactly where its engine is not installed",
            choice.label()
        );
    }

    unsafe {
        let _ = DestroyMenu(parent);
    }
}

/// `submenus::path_row_label` on a converter path (Office/ArtCraft path rows, and MPV's installs
/// alike): shortened from the front to `OFFICE_LABEL_BUDGET`, keeping the executable name and
/// the folder that identifies the converter under `…\`.
#[test]
fn a_converter_row_names_the_program_it_runs() {
    assert_eq!(
        submenus::path_row_label(
            PathBuf::from(r"C:\downloads\Programs\ONLYOFFICE\DocumentBuilder\docbuilder.exe")
                .as_path(),
            submenus::OFFICE_LABEL_BUDGET
        ),
        "…\\Programs\\ONLYOFFICE\\DocumentBuilder\\docbuilder.exe"
    );
}

/// `append_office_engine_menu` bullet placement: `Microsoft Office` (row 0) bulleted only when
/// selected; `LibreOffice`/`ONLYOFFICE` parents plain, bullet on the active path row when
/// selected, neither row marked otherwise; `ArtCraft` `Enabled` checked iff `ArtCraft` is the
/// engine, and `ART_CRAFT_ENGINES` path rows carry a source bullet (manual if the picked file
/// exists, else detected) regardless of engine in force; `Fallback` keeps its own in its submenu.
/// GOTCHA: a radio bullet cannot cross from a submenu to its parent row, hence the path-row mark.
#[test]
fn only_the_engine_in_force_carries_a_bullet() {
    use submenus::append_office_engine_menu;
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuState, GetMenuStringW, GetSubMenu, HMENU, MFS_CHECKED,
        MF_BYPOSITION,
    };

    fn checked(menu: HMENU, position: u32) -> bool {
        (unsafe { GetMenuState(menu, position, MF_BYPOSITION) } & MFS_CHECKED.0) != 0
    }

    fn text(menu: HMENU, position: u32) -> String {
        let mut buffer = [0u16; 64];
        let written = unsafe { GetMenuStringW(menu, position, Some(&mut buffer), MF_BYPOSITION) };
        String::from_utf16_lossy(&buffer[..written as usize])
    }

    let picked = std::env::temp_dir().join("rust-hover-preview-wordcraft-picked.exe");
    std::fs::write(&picked, b"a program this test never runs").expect("a picked program");

    /// Expected bullet pair `[detected, manual]` for a trio member's `[detected row, picker row]`:
    /// picker marked when a picked program exists (`manual`), else detected row marked when
    /// `cli_office_render::detected_program` finds one on this machine, else neither.
    /// XREF: same host-answer pattern as `an_office_engine_row_is_greyed_where_the_engine_is_not_here`.
    fn trio_rows(engine: OfficeEngine, manual: bool) -> [bool; 2] {
        let detected = crate::engines::cli_office_render::detected_program(engine).is_some();
        [detected && !manual, manual]
    }

    let cases = [
        (
            crate::config::config::AppConfig {
                office_engine: OfficeEngine::LibreOffice,
                libreoffice_path: picked.to_string_lossy().into_owned(),
                ..Default::default()
            },
            [false, false, false, false],
            [false, true],
            [false, false],
            false,
            false,
        ),
        (
            crate::config::config::AppConfig {
                office_engine: OfficeEngine::OnlyOffice,
                ..Default::default()
            },
            [false, false, false, false],
            [false, false],
            [true, false],
            false,
            false,
        ),
        (
            crate::config::config::AppConfig {
                office_engine: OfficeEngine::ArtCraft,
                wordcraft_path: picked.to_string_lossy().into_owned(),
                ..Default::default()
            },
            [false, false, false, false],
            [false, false],
            [false, false],
            true,
            true,
        ),
        (
            crate::config::config::AppConfig::default(),
            [true, false, false, false],
            [false, false],
            [false, false],
            false,
            false,
        ),
    ];

    for (config, top, libreoffice, onlyoffice, artcraft_enabled, wordcraft_manual) in cases {
        let parent = unsafe { CreatePopupMenu().unwrap() };
        append_office_engine_menu(parent, &config);
        let menu = unsafe { GetSubMenu(parent, 0) };

        for (position, expected) in top.iter().enumerate() {
            assert_eq!(
                checked(menu, position as u32),
                *expected,
                "top row {position} under {:?}",
                config.office_engine
            );
        }
        assert_eq!(text(menu, 1), "LibreOffice", "the parent row is plain");
        assert_eq!(text(menu, 2), "ONLYOFFICE", "the parent row is plain");
        assert_eq!(text(menu, 3), "ArtCraft", "the parent row is plain");
        assert!(!checked(menu, 5), "the Fallback parent row is plain");

        let libreoffice_menu = unsafe { GetSubMenu(menu, 1) };
        for (position, expected) in libreoffice.iter().enumerate() {
            assert_eq!(
                checked(libreoffice_menu, position as u32),
                *expected,
                "LibreOffice path row {position} under {:?}",
                config.office_engine
            );
        }

        let onlyoffice_menu = unsafe { GetSubMenu(menu, 2) };
        for (position, expected) in onlyoffice.iter().enumerate() {
            assert_eq!(
                checked(onlyoffice_menu, position as u32),
                *expected,
                "ONLYOFFICE path row {position} under {:?}",
                config.office_engine
            );
        }

        let artcraft_menu = unsafe { GetSubMenu(menu, 3) };
        assert_eq!(
            checked(artcraft_menu, 0),
            artcraft_enabled,
            "Enabled carries the bullet exactly while the trio is the engine, under {:?}",
            config.office_engine
        );

        let members = [
            (OfficeEngine::WordCraft, wordcraft_manual),
            (OfficeEngine::DeckCraft, false),
            (OfficeEngine::GridCraft, false),
        ];
        for (index, (member, manual)) in members.iter().enumerate() {
            let member_menu = unsafe { GetSubMenu(artcraft_menu, 2 + index as i32) };
            for (position, expected) in trio_rows(*member, *manual).iter().enumerate() {
                assert_eq!(
                    checked(member_menu, position as u32),
                    *expected,
                    "{} path row {position} under {:?}",
                    member.label(),
                    config.office_engine
                );
            }
        }

        let fallback_menu = unsafe { GetSubMenu(menu, 5) };
        assert!(
            checked(fallback_menu, 0),
            "the fallback in force keeps its own bullet, in its own submenu"
        );

        unsafe {
            let _ = DestroyMenu(parent);
        }
    }

    let _ = std::fs::remove_file(&picked);
}

/// Root placement: `Information` between `Scaling` and `Background`; root `Pin Mode` has no
/// `Info` row.
///
/// `Information` rows: `Verbosity` (how much chrome text after the file name; `Hover Preview`:
/// `Standard (Default)`, `Verbose`, `More Verbose`; `Pin Mode`: `Filename Only`, `Standard
/// (Default)`, `Verbose`), rule, one-of-four chrome style (`Chrome Bar`, `Chrome Bar
/// (Transparent)`, `Info Panel`, `None (Default)`).
/// `Info Panel` rows: `Persist in Pin Mode` (default false), `Position` (`Best (Default)`, `Top`,
/// `Bottom`, `Left`, `Right`), `Columns` (`Horizontal`: `Single Line` + `One Column` … `Five
/// Columns`; `Vertical`: `One Column` … `Five Columns` only).
/// CONTRACT: `info_panel_position_at`/`info_panel_mode_at` positional lookups (`None` past end);
/// defaults `Standard` verbosity both, `None`, `Best`, `SingleLine`, `OneColumn`, persist false.
#[test]
fn the_information_submenu_says_how_much_a_preview_says_and_what_chrome_it_wears() {
    use windows::Win32::UI::WindowsAndMessaging::{
        CreatePopupMenu, DestroyMenu, GetMenuItemCount, GetMenuItemID, GetMenuState,
        GetMenuStringW, GetSubMenu, HMENU, MFS_CHECKED, MF_BYPOSITION,
    };

    fn submenu_named(menu: HMENU, label: &str) -> Option<HMENU> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(unsafe { GetSubMenu(menu, position as i32) });
            }
        }
        None
    }

    fn position_of(menu: HMENU, label: &str) -> Option<u32> {
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            if String::from_utf16_lossy(&text[..written as usize]) == label {
                return Some(position);
            }
        }
        None
    }

    fn rows_of(menu: HMENU) -> Vec<Option<String>> {
        let mut rows = Vec::new();
        for position in 0..unsafe { GetMenuItemCount(menu) } as u32 {
            let mut text = [0u16; 160];
            let written = unsafe { GetMenuStringW(menu, position, Some(&mut text), MF_BYPOSITION) };
            rows.push((written != 0).then(|| String::from_utf16_lossy(&text[..written as usize])));
        }
        rows
    }

    fn assert_radio(menu: HMENU, ids: &[u16], checked_at: usize, what: &str) {
        for (position, id) in ids.iter().enumerate() {
            assert_eq!(
                unsafe { GetMenuItemID(menu, position as i32) },
                *id as u32,
                "{what} row {position} has its own id"
            );
            let state = unsafe { GetMenuState(menu, position as u32, MF_BYPOSITION) };
            assert_eq!(
                state & MFS_CHECKED.0 != 0,
                position == checked_at,
                "only the answer at {checked_at} is radio-marked for {what} at {position}"
            );
        }
    }

    fn mode_ids(base: u16, count: u16) -> Vec<u16> {
        (0..count).map(|index| base + index).collect()
    }

    let defaults = crate::config::config::AppConfig::default();
    assert_eq!(defaults.pin_info_mode, DEFAULT_PIN_INFO_MODE);
    assert_eq!(defaults.pin_info_mode, PinInfoMode::Standard);
    assert_eq!(defaults.hover_info_mode, DEFAULT_HOVER_INFO_MODE);
    assert_eq!(defaults.hover_info_mode, HoverInfoMode::Standard);
    assert_eq!(defaults.hover_chrome_bar, DEFAULT_HOVER_CHROME_BAR);
    assert_eq!(defaults.hover_chrome_bar, HoverChromeBar::None);
    assert_eq!(
        defaults.hover_chrome_transparency,
        DEFAULT_HOVER_CHROME_TRANSPARENCY
    );
    assert_eq!(
        defaults.hover_info_panel_position,
        DEFAULT_INFO_PANEL_POSITION
    );
    assert_eq!(defaults.hover_info_panel_position, InfoPanelPosition::Best);
    assert_eq!(
        defaults.hover_info_panel_horizontal,
        DEFAULT_INFO_PANEL_HORIZONTAL
    );
    assert_eq!(
        defaults.hover_info_panel_horizontal,
        InfoPanelMode::SingleLine
    );
    assert_eq!(
        defaults.hover_info_panel_vertical,
        DEFAULT_INFO_PANEL_VERTICAL
    );
    assert_eq!(defaults.hover_info_panel_vertical, InfoPanelMode::OneColumn);
    assert_eq!(
        defaults.hover_info_panel_persist_in_pin_mode,
        DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE
    );
    assert!(!defaults.hover_info_panel_persist_in_pin_mode);

    assert_eq!(
        pin_info_mode_label(PinInfoMode::FilenameOnly),
        "Filename Only"
    );
    assert_eq!(
        pin_info_mode_label(PinInfoMode::Standard),
        "Standard (Default)"
    );
    assert_eq!(pin_info_mode_label(PinInfoMode::Verbose), "Verbose");
    assert_eq!(
        hover_info_mode_label(HoverInfoMode::Standard),
        "Standard (Default)"
    );
    assert_eq!(hover_info_mode_label(HoverInfoMode::Verbose), "Verbose");
    assert_eq!(
        hover_info_mode_label(HoverInfoMode::ExtremelyDetailed),
        "More Verbose"
    );
    assert_eq!(
        hover_chrome_bar_label(HoverChromeBar::ChromeBar),
        "Chrome Bar"
    );
    assert_eq!(
        hover_chrome_bar_label(HoverChromeBar::ChromeBarTransparent),
        "Chrome Bar (Transparent)"
    );
    assert_eq!(
        hover_chrome_bar_label(HoverChromeBar::InfoPanel),
        "Info Panel"
    );
    assert_eq!(
        hover_chrome_bar_label(HoverChromeBar::None),
        "None (Default)"
    );
    for (mode, label) in [
        (InfoPanelMode::SingleLine, "Single Line"),
        (InfoPanelMode::OneColumn, "One Column"),
        (InfoPanelMode::TwoColumns, "Two Columns"),
        (InfoPanelMode::ThreeColumns, "Three Columns"),
        (InfoPanelMode::FourColumns, "Four Columns"),
        (InfoPanelMode::FiveColumns, "Five Columns"),
    ] {
        assert_eq!(info_panel_mode_label(mode), label);
    }
    for (position, label) in [
        (InfoPanelPosition::Best, "Best (Default)"),
        (InfoPanelPosition::Top, "Top"),
        (InfoPanelPosition::Bottom, "Bottom"),
        (InfoPanelPosition::Left, "Left"),
        (InfoPanelPosition::Right, "Right"),
    ] {
        assert_eq!(info_panel_position_label(position), label);
    }
    for (index, position) in InfoPanelPosition::ALL.iter().copied().enumerate() {
        assert_eq!(info_panel_position_at(index as u16), Some(position));
    }
    assert_eq!(
        info_panel_position_at(InfoPanelPosition::ALL.len() as u16),
        None
    );
    for (index, mode) in InfoPanelMode::ALL.iter().copied().enumerate() {
        assert_eq!(info_panel_mode_at(true, index as u16), Some(mode));
    }
    assert_eq!(
        info_panel_mode_at(true, InfoPanelMode::ALL.len() as u16),
        None
    );
    for (index, mode) in InfoPanelMode::VERTICAL.iter().copied().enumerate() {
        assert_eq!(info_panel_mode_at(false, index as u16), Some(mode));
    }
    assert_eq!(
        info_panel_mode_at(false, InfoPanelMode::VERTICAL.len() as u16),
        None
    );
    assert_eq!(
        info_panel_mode_at(false, 0),
        Some(InfoPanelMode::OneColumn),
        "the vertical submenu opens on one column now that Single Line is gone"
    );

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    let menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(menu, &defaults).is_some() });

    let scaling = position_of(menu, "Scaling").expect("the tray has a Scaling row");
    let information = position_of(menu, "Information").expect("the tray has an Information row");
    let background = position_of(menu, "Background").expect("the tray has a Background row");
    assert!(
        scaling < information && information < background,
        "Information sits above Background and below Scaling (Scaling at {scaling}, Information at {information}, Background at {background})"
    );

    let pin_menu = submenu_named(menu, "Pin Mode").expect("the tray has a Pin Mode submenu");
    assert!(
        submenu_named(pin_menu, "Info").is_none() && position_of(pin_menu, "Info").is_none(),
        "Pin Mode no longer carries an Info row"
    );

    let info = submenu_named(menu, "Information").expect("the tray has an Information submenu");
    assert_eq!(
        rows_of(info),
        vec![
            Some("Verbosity".to_string()),
            None,
            Some("Chrome Bar".to_string()),
            Some("Chrome Bar (Transparent)".to_string()),
            Some("Info Panel".to_string()),
            Some("None (Default)".to_string()),
        ],
        "Verbosity, a rule, the two chrome bars, the Info Panel submenu and None"
    );
    for position in 2..6u32 {
        let state = unsafe { GetMenuState(info, position, MF_BYPOSITION) };
        assert_eq!(
            state & MFS_CHECKED.0 != 0,
            position == 5,
            "only None is radio-marked at {position}"
        );
    }
    assert_eq!(
        unsafe { GetMenuItemID(info, 2) },
        ID_TRAY_HOVER_CHROME_BAR as u32
    );
    assert_eq!(
        unsafe { GetMenuItemID(info, 3) },
        ID_TRAY_HOVER_CHROME_BAR_TRANSPARENT as u32
    );
    assert_eq!(
        unsafe { GetMenuItemID(info, 5) },
        ID_TRAY_HOVER_CHROME_BAR_NONE as u32
    );

    let panel = submenu_named(info, "Info Panel").expect("Information has Info Panel");
    assert_eq!(
        rows_of(panel),
        vec![
            Some("Persist in Pin Mode".to_string()),
            Some("Position".to_string()),
            Some("Columns".to_string()),
        ],
        "Info Panel has Persist in Pin Mode above Position above Columns"
    );
    assert_eq!(
        unsafe { GetMenuItemID(panel, 0) },
        ID_TRAY_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE as u32
    );
    assert!(
        unsafe { GetMenuState(panel, 0, MF_BYPOSITION) } & MFS_CHECKED.0 == 0,
        "Persist in Pin Mode starts unchecked"
    );
    let position_menu = submenu_named(panel, "Position").expect("Info Panel has Position");
    assert_eq!(
        rows_of(position_menu),
        vec![
            Some("Best (Default)".to_string()),
            Some("Top".to_string()),
            Some("Bottom".to_string()),
            Some("Left".to_string()),
            Some("Right".to_string()),
        ]
    );
    assert_radio(
        position_menu,
        &(0..5u16)
            .map(|index| ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE + index)
            .collect::<Vec<_>>(),
        0,
        "Info Panel position",
    );

    let columns = submenu_named(panel, "Columns").expect("Info Panel has Columns");
    assert_eq!(
        rows_of(columns),
        vec![Some("Horizontal".to_string()), Some("Vertical".to_string()),]
    );
    let horizontal = submenu_named(columns, "Horizontal").expect("Columns has Horizontal");
    assert_eq!(
        rows_of(horizontal),
        vec![
            Some("Single Line".to_string()),
            Some("One Column".to_string()),
            Some("Two Columns".to_string()),
            Some("Three Columns".to_string()),
            Some("Four Columns".to_string()),
            Some("Five Columns".to_string()),
        ]
    );
    assert_radio(
        horizontal,
        &mode_ids(ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE, 6),
        0,
        "Info Panel horizontal columns",
    );
    let vertical = submenu_named(columns, "Vertical").expect("Columns has Vertical");
    assert_eq!(
        rows_of(vertical),
        vec![
            Some("One Column".to_string()),
            Some("Two Columns".to_string()),
            Some("Three Columns".to_string()),
            Some("Four Columns".to_string()),
            Some("Five Columns".to_string()),
        ],
        "the vertical side lists only the column arrangements"
    );
    assert_radio(
        vertical,
        &mode_ids(ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE, 5),
        0,
        "Info Panel vertical columns",
    );

    let verbosity = submenu_named(info, "Verbosity").expect("Information has a Verbosity submenu");
    assert_eq!(
        rows_of(verbosity),
        vec![
            Some("Hover Preview".to_string()),
            Some("Pin Mode".to_string()),
        ],
        "Verbosity has a Hover Preview half and a Pin Mode half"
    );

    let hover = submenu_named(verbosity, "Hover Preview").expect("Verbosity has Hover Preview");
    assert_eq!(
        rows_of(hover),
        vec![
            Some("Standard (Default)".to_string()),
            Some("Verbose".to_string()),
            Some("More Verbose".to_string()),
        ]
    );
    assert_radio(
        hover,
        &[
            ID_TRAY_HOVER_INFO_STANDARD,
            ID_TRAY_HOVER_INFO_VERBOSE,
            ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED,
        ],
        0,
        "Hover Preview verbosity",
    );

    let pin_info = submenu_named(verbosity, "Pin Mode").expect("Verbosity has Pin Mode");
    assert_eq!(
        rows_of(pin_info),
        vec![
            Some("Filename Only".to_string()),
            Some("Standard (Default)".to_string()),
            Some("Verbose".to_string()),
        ]
    );
    assert_radio(
        pin_info,
        &[
            ID_TRAY_PIN_INFO_FILENAME_ONLY,
            ID_TRAY_PIN_INFO_STANDARD,
            ID_TRAY_PIN_INFO_VERBOSE,
        ],
        1,
        "Pin Mode verbosity",
    );

    let _ = unsafe { DestroyMenu(menu) };

    // With `HoverChromeBar::InfoPanel` set: only `Info Panel` (position 4) is checked among chrome
    // rows 2..6 (bars and None stay unchecked — one-of-four choice); Persist ticks from its
    // setting and Position/Columns radio-mark the chosen entries.
    let mut panel_config = defaults.clone();
    panel_config.hover_chrome_bar = HoverChromeBar::InfoPanel;
    panel_config.hover_info_panel_position = InfoPanelPosition::Bottom;
    panel_config.hover_info_panel_horizontal = InfoPanelMode::TwoColumns;
    panel_config.hover_info_panel_vertical = InfoPanelMode::ThreeColumns;
    panel_config.hover_info_panel_persist_in_pin_mode = true;
    let panel_menu = unsafe { CreatePopupMenu().unwrap() };
    assert!(unsafe { menus::populate_context_menu(panel_menu, &panel_config).is_some() });
    let panel_info = submenu_named(panel_menu, "Information").expect("Information submenu");
    for position in 2..6u32 {
        let state = unsafe { GetMenuState(panel_info, position, MF_BYPOSITION) };
        assert_eq!(
            state & MFS_CHECKED.0 != 0,
            position == 4,
            "only Info Panel is marked at {position} when the panel is on"
        );
    }
    let panel_sub = submenu_named(panel_info, "Info Panel").expect("Info Panel");
    assert!(
        unsafe { GetMenuState(panel_sub, 0, MF_BYPOSITION) } & MFS_CHECKED.0 != 0,
        "Persist in Pin Mode is checked when the setting is on"
    );
    let panel_position = submenu_named(panel_sub, "Position").expect("Position");
    assert_radio(
        panel_position,
        &(0..5u16)
            .map(|index| ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE + index)
            .collect::<Vec<_>>(),
        2,
        "Info Panel position",
    );
    let panel_columns = submenu_named(panel_sub, "Columns").expect("Columns");
    let panel_horizontal = submenu_named(panel_columns, "Horizontal").expect("Horizontal");
    assert_radio(
        panel_horizontal,
        &mode_ids(ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE, 6),
        2,
        "Info Panel horizontal columns",
    );
    let panel_vertical = submenu_named(panel_columns, "Vertical").expect("Vertical");
    assert_radio(
        panel_vertical,
        &mode_ids(ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE, 5),
        2,
        "Info Panel vertical columns",
    );
    let _ = unsafe { DestroyMenu(panel_menu) };
}

/// `Information → Info Panel → Persist in Pin Mode`: on flips the flag and sets
/// `hover_chrome_bar = HoverChromeBar::InfoPanel`; off flips the flag only.
/// CONTRACT: `publish_config_change(..., &[PreviewMessage::Refresh])` on both directions.
#[test]
fn persist_in_pin_mode_toggles_and_turns_the_info_panel_on() {
    use crate::app::seam::{self, PreviewMessage};
    use std::sync::mpsc::channel;

    let _folder = crate::config::config::ConfigFolderOfItsOwn::take();
    crate::config::commit_config(|config| {
        config.hover_info_panel_persist_in_pin_mode = false;
        config.hover_chrome_bar = HoverChromeBar::None;
    });

    let (tx, rx) = channel();
    let prev_sender = seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner())
        .replace(tx);

    commands::toggle_hover_info_panel_persist_in_pin_mode();

    let msgs: Vec<PreviewMessage> = rx.try_iter().collect();
    assert!(msgs
        .iter()
        .any(|message| matches!(message, PreviewMessage::ConfigChanged)));
    assert!(msgs
        .iter()
        .any(|message| matches!(message, PreviewMessage::Refresh)));
    {
        let config = crate::config::snapshot();
        assert!(config.hover_info_panel_persist_in_pin_mode);
        assert_eq!(config.hover_chrome_bar, HoverChromeBar::InfoPanel);
    }

    commands::toggle_hover_info_panel_persist_in_pin_mode();
    {
        let config = crate::config::snapshot();
        assert!(!config.hover_info_panel_persist_in_pin_mode);
        assert_eq!(
            config.hover_chrome_bar,
            HoverChromeBar::InfoPanel,
            "turning persistence off leaves the panel style as it was"
        );
    }

    *seam::PREVIEW_SENDER
        .lock()
        .unwrap_or_else(|e| e.into_inner()) = prev_sender;
}
