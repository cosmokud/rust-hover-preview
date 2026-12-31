//! Tray command ids and the choice tables each menu lists.
//!
//! Every row and submenu range is allocated sequentially by `define_tray_ids!` from `base = 1001`;
//! `ALL_COMMAND_SPANS` (test-only) is checked for disjoint, non-empty spans and against the dispatch
//! ranges in `src/shell/tray/event_loop.rs` by `src/shell/tray/tests.rs`.

use crate::config::config::{
    AudioSeek, AvoidMode, EngineIdle, OfficeEngine, OfficeFallback, PinEndOfFile, PreviewScale,
    TextTheme, TransparentBackground, VideoEngine, VOLUME_CHOICES,
};
use once_cell::sync::Lazy;
use std::sync::Mutex;
use windows::core::{w, PCWSTR};
use windows::Win32::UI::WindowsAndMessaging::WM_USER;

pub(super) const WM_TRAYICON: u32 = WM_USER + 1;
pub(super) const WM_TRAY_INSTALL_FINISHED: u32 = WM_USER + 2;
pub(super) const WM_TRAY_UPDATE_INSTALLED: u32 = WM_USER + 3;
#[allow(dead_code)]
pub(super) const WM_TRAY_TICK: u32 = WM_USER + 4;
/// Ends the tray loop: posted by `hand_over_to_the_successor` (`src/shell/tray/commands/toggles.rs`)
/// once a successor copy holds the single-instance name; the tray proc clears `RUNNING` and calls
/// `PostQuitMessage` (`src/shell/tray/event_loop.rs`).
pub(super) const WM_TRAY_LEAVE: u32 = WM_USER + 5;
/// Posted when a silent update install becomes owed (`src/app/updates.rs::note_install_awaited` ->
/// `src/shell/tray/event_loop.rs::note_install_awaited`); the tray arms its 1 s due timer (`TIMER_DUE`,
/// `DUE_TICK_MS`) iff `updates::awaiting_install()`. See `AWAITING_INSTALL` (`src/app/updates.rs`).
pub(super) const WM_TRAY_INSTALL_AWAITING: u32 = WM_USER + 6;
pub(super) const TIMER_CHECK: usize = 1;
pub(super) const TIMER_DUE: usize = 2;
pub(super) const DUE_TICK_MS: u32 = 1000;

/// Span widths for the table-driven submenu ranges: `Components` codecs, MPV installs, `FFmpeg` installs,
/// and `Components` -> Install rows. Each matching `ID_TRAY_*_BASE` takes its width in `define_tray_ids!`.
pub(super) const CODEC_COMMANDS: u16 = 64;
pub(super) const MPV_COMMANDS: u16 = 16;
pub(super) const FFMPEG_COMMANDS: u16 = 16;
pub(super) const INSTALL_COMMANDS: u16 = 10;

/// Office engines with a program of their own to point at, in `append_office_engine_menu`
/// (`src/shell/tray/submenus.rs`) order: `LibreOffice`, then `ONLYOFFICE`.
/// XREF: `ID_TRAY_OFFICE_PATH_BASE` span = len * `OFFICE_PATH_ITEMS`.
pub(super) const OFFICE_PATH_ENGINES: [OfficeEngine; 2] =
    [OfficeEngine::LibreOffice, OfficeEngine::OnlyOffice];
/// Rows per engine path submenu: detected program (offset 0), picker (offset 1). Shared by
/// `OFFICE_PATH_ENGINES` and `ART_CRAFT_ENGINES` (`append_office_path_menu` / `append_artcraft_path_menu`).
pub(super) const OFFICE_PATH_ITEMS: usize = 2;

/// `ArtCraft` trio in `append_artcraft_menu` order: `WordCraft`, `DeckCraft`, `GridCraft`. Each gets
/// `OFFICE_PATH_ITEMS` path rows (detected, picker) at
/// `ID_TRAY_ARTCRAFT_PATH_BASE + index * OFFICE_PATH_ITEMS`; the single `ID_TRAY_ARTCRAFT_ENABLED` row
/// selects the trio as Office engine (path rows only choose a program).
pub(super) const ART_CRAFT_ENGINES: [OfficeEngine; 3] = [
    OfficeEngine::WordCraft,
    OfficeEngine::DeckCraft,
    OfficeEngine::GridCraft,
];
/// Cap on custom themes listed under `Theme` (`src/shell/tray/menus.rs` truncates the list) and ID
/// span of `ID_TRAY_THEME_CUSTOM_BASE`.
pub(super) const MAX_TRAY_CUSTOM_THEMES: usize = 200;
/// ID width of the `Language` submenu radio range (`ID_TRAY_LANGUAGE_SYSTEM` first, then
/// `ID_TRAY_LANGUAGE_BASE..+width`): every baked locale plus user `lang/*.json` files.
/// INVARIANT: `populate_language_menu` (`src/shell/tray/menus.rs`) caps its radio rows at
/// `MAX_TRAY_LANGUAGES` via `listed_languages`, so `ID_TRAY_LANGUAGE_BASE + index` never spills
/// into `ID_TRAY_LANGUAGE_OPEN_FOLDER` even when `lang::locales().len()` grows past this width
/// (locales past the cap are simply not listed as radio rows; their folder actions still resolve).
pub(super) const MAX_TRAY_LANGUAGES: usize = 64;

pub(super) const VIDEO_ENGINE_CHOICES: [VideoEngine; 5] = [
    VideoEngine::Best,
    VideoEngine::Mpv,
    VideoEngine::Ffmpeg,
    VideoEngine::Native,
    VideoEngine::Hybrid,
];

pub(super) const BACKGROUND_CHOICES: [TransparentBackground; 4] = [
    TransparentBackground::Transparent,
    TransparentBackground::Black,
    TransparentBackground::White,
    TransparentBackground::Checkerboard,
];

pub(super) const HTML_BACKGROUND_CHOICES: [TransparentBackground; 3] = [
    TransparentBackground::White,
    TransparentBackground::Black,
    TransparentBackground::Checkerboard,
];

pub(super) const DDS_BACKGROUND_CHOICES: [TransparentBackground; 2] =
    [TransparentBackground::Black, TransparentBackground::White];

pub(super) const ZOOM_BACKGROUND_CHOICES: [TransparentBackground; 3] = [
    TransparentBackground::Black,
    TransparentBackground::White,
    TransparentBackground::Checkerboard,
];

/// The fallbacks `Engine → Office Engine → Fallback` offers, in the order it lists them.
pub(super) const OFFICE_FALLBACK_CHOICES: [OfficeFallback; 5] = [
    OfficeFallback::Best,
    OfficeFallback::MicrosoftOffice,
    OfficeFallback::LibreOffice,
    OfficeFallback::OnlyOffice,
    OfficeFallback::ArtCraft,
];

pub(super) const AUDIO_SEEK_CHOICES: [AudioSeek; 4] = [
    AudioSeek::Remember,
    AudioSeek::Start,
    AudioSeek::Middle,
    AudioSeek::Random,
];

pub(super) const AVOID_CHOICES: [AvoidMode; 4] = [
    AvoidMode::Off,
    AvoidMode::Filename,
    AvoidMode::FilenameColumn,
    AvoidMode::Details,
];

pub(super) const TIMING_DELAY_CHOICES_MS: [u64; 15] = [
    0, 25, 50, 100, 150, 200, 250, 300, 400, 500, 600, 700, 800, 900, 1000,
];

pub(super) const TICK_CHOICES_MS: [u64; 5] = [15, 31, 47, 63, 78];

pub(super) const PIN_END_OF_FILE_CHOICES: [PinEndOfFile; 3] = [
    PinEndOfFile::Pause,
    PinEndOfFile::Loop,
    PinEndOfFile::Continue,
];

pub(super) const DOCUMENT_SCALE_CHOICES: [PreviewScale; 5] = [
    PreviewScale::FitToScreen,
    PreviewScale::Percent(75),
    PreviewScale::Percent(50),
    PreviewScale::Percent(25),
    PreviewScale::Percent(10),
];

pub(super) const BITMAP_SCALE_CHOICES: [PreviewScale; 12] = [
    PreviewScale::FitToScreen,
    PreviewScale::FitToScreenReduced(75),
    PreviewScale::FitToScreenReduced(50),
    PreviewScale::FitToScreenReduced(25),
    PreviewScale::FitToScreenReduced(10),
    PreviewScale::Percent(400),
    PreviewScale::Percent(300),
    PreviewScale::Percent(200),
    PreviewScale::Percent(150),
    PreviewScale::Percent(100),
    PreviewScale::Percent(50),
    PreviewScale::Percent(25),
];

pub(super) const AUDIO_SCALE_CHOICES: [PreviewScale; 6] = [
    PreviewScale::Percent(25),
    PreviewScale::Percent(20),
    PreviewScale::Percent(15),
    PreviewScale::Percent(10),
    PreviewScale::Percent(7),
    PreviewScale::Percent(5),
];
/// Sizes `Performance -> Memory -> Image` offers, in MB, largest first: `16 GB` at the top down to
/// `0`. Spans both ends of `sanitize_image_cache_mb`'s range (`0..=MAX_IMAGE_CACHE_MB`); a hand-edited
/// in-range value not listed here leaves nothing checked rather than rounding.
pub(super) const IMAGE_CACHE_SIZE_CHOICES_MB: [u32; 12] =
    [16384, 8192, 4096, 2048, 1024, 512, 256, 128, 64, 32, 16, 0];

pub(super) const DISK_CACHE_SIZE_CHOICES_MB: [u32; 15] = [
    131072, 65536, 32768, 16384, 8192, 4096, 2048, 1024, 512, 256, 128, 64, 32, 16, 0,
];

pub(super) const DECODE_BUDGET_CHOICES_GB: [f32; 6] = [16.0, 8.0, 4.0, 2.0, 1.0, 0.5];

/// Sizes `Performance -> Memory -> Others` offers, in MB, largest first: parsed documents/listing texts,
/// archive listings and the `ImageMagick` developed picture, held between hovers under one total
/// (`src/others_cache.rs::trim`).
///
/// Same values as `IMAGE_CACHE_SIZE_CHOICES_MB`, including `0`: a budget of nothing means "hold nothing
/// between hovers"; range bounds match `sanitize_others_cache_mb` (`0..=MAX_OTHERS_CACHE_MB`).
pub(super) const OTHERS_CACHE_SIZE_CHOICES_MB: [u32; 12] =
    [16384, 8192, 4096, 2048, 1024, 512, 256, 128, 64, 32, 16, 0];

pub(super) const ANIMATED_WEBP_BUDGET_CHOICES_MB: [u32; 8] =
    [8192, 4096, 2048, 1024, 512, 256, 128, 64];

pub(super) const ENGINE_IDLE_CHOICES: [EngineIdle; 9] = [
    EngineIdle::Indefinite,
    EngineIdle::Seconds(3600),
    EngineIdle::Seconds(1800),
    EngineIdle::Seconds(600),
    EngineIdle::Seconds(300),
    EngineIdle::Seconds(60),
    EngineIdle::Seconds(30),
    EngineIdle::Seconds(0),
    EngineIdle::Away,
];

pub(super) const AFK_TIMER_CHOICES_SECS: [u64; 7] = [3600, 1800, 600, 300, 60, 30, 15];

/// Sequential, collision-free allocator for every tray command id and submenu range.
/// Each id is `base (1001)` plus the sum of preceding widths (`TRAY_ID_STARTS`).
/// INVARIANT: members of a contiguous `CheckMenuRadioItem` range must stay adjacent and in the order
/// the menu passes `first..last`: `ID_TRAY_PREVIEW_MODE_*` (4), `ID_TRAY_TOGGLE_KEY_*` (3),
/// `ID_TRAY_TRIGGER_DISABLE`/`ID_TRAY_TRIGGER_ENABLE`, `ID_TRAY_POSITION_FOLLOW`/`ID_TRAY_POSITION_BEST`,
/// `ID_TRAY_LANGUAGE_SYSTEM`..`ID_TRAY_LANGUAGE_BASE`, pin info (3), hover info (3), and the panel
/// position/horizontal/vertical bases. `ALL_COMMAND_SPANS` (test-only) feeds `src/shell/tray/tests.rs`.
macro_rules! define_tray_ids {
    (
        base = $start:expr;
        $( $name:ident : $width:expr ),* $(,)?
    ) => {
        #[allow(non_camel_case_types)]
        #[repr(usize)]
        enum TrayIdSlot {
            $( $name, )*
            _Count,
        }

        const TRAY_ID_WIDTHS: [u16; TrayIdSlot::_Count as usize] = [
            $( $width as u16, )*
        ];

        const TRAY_ID_STARTS: [u16; TrayIdSlot::_Count as usize] = {
            let mut starts = [0u16; TrayIdSlot::_Count as usize];
            let mut cur: u16 = $start;
            let mut i = 0;
            while i < starts.len() {
                starts[i] = cur;
                cur += TRAY_ID_WIDTHS[i];
                i += 1;
            }
            starts
        };

        $(
            pub(super) const $name: u16 = TRAY_ID_STARTS[TrayIdSlot::$name as usize];
        )*

        #[cfg(test)]
        pub(super) const ALL_COMMAND_SPANS: &[(&str, u16, u16)] = &[
            $( (stringify!($name), $name, $name + ($width as u16)), )*
        ];
    };
}

define_tray_ids! {
    base = 1001;

    ID_TRAY_EXIT : 1,
    ID_TRAY_STARTUP : 1,
    // Under `Run at Startup` (`ID_TRAY_STARTUP`): logon elevation, and what an elevated copy does with
    // the programs it hands a file over to (`src/shell/tray/menus.rs` System submenu).
    ID_TRAY_RUN_AS_ADMINISTRATOR : 1,
    ID_TRAY_ELEVATE_HAND_OFFS : 1,
    ID_TRAY_ENABLE : 1,
    // Preview Mode submenu's 4 answers and Toggle Key submenu's 3 targets: two contiguous
    // `CheckMenuRadioItem` ranges (`src/shell/tray/menus.rs`).
    ID_TRAY_PREVIEW_MODE_BOTH : 1,
    ID_TRAY_PREVIEW_MODE_PROMOTION : 1,
    ID_TRAY_PREVIEW_MODE_HOVER : 1,
    ID_TRAY_PREVIEW_MODE_PIN : 1,
    ID_TRAY_TOGGLE_KEY_BOTH : 1,
    ID_TRAY_TOGGLE_KEY_HOVER : 1,
    ID_TRAY_TOGGLE_KEY_PIN : 1,
    ID_TRAY_UPDATE : 1,
    ID_TRAY_OPEN_CONFIG : 1,
    // `System -> Language` submenu radio range: `ID_TRAY_LANGUAGE_SYSTEM` (Windows' own language) first,
    // then one row per `lang::locales()` entry (`MAX_TRAY_LANGUAGES` IDs), then rows that act on the
    // folder. INVARIANT: SYSTEM stays directly before BASE — `populate_language_menu` calls
    // `CheckMenuRadioItem(SYSTEM..BASE + locales.len() - 1)`.
    ID_TRAY_LANGUAGE_SYSTEM : 1,
    ID_TRAY_LANGUAGE_BASE : MAX_TRAY_LANGUAGES,
    ID_TRAY_LANGUAGE_OPEN_FOLDER : 1,
    ID_TRAY_LANGUAGE_MERGE : 1,
    ID_TRAY_LANGUAGE_USE_BUILTIN : 1,
    ID_TRAY_RESET_SETTINGS : 1,
    ID_TRAY_RESET_LISTS : 1,
    ID_TRAY_CHECK_UPDATES : 1,
    ID_TRAY_SILENT_AUTO_UPDATE : 1,

    // Pin Mode rows. No Enable row exists: whether a pin may be taken up is decided by the Preview Mode /
    // Toggle Key gates (`src/shell/tray/menus.rs`); no id is allocated for one.
    ID_TRAY_PIN_RESTORE : 1,
    ID_TRAY_PIN_ALWAYS_ON_TOP : 1,
    ID_TRAY_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW : 1,
    ID_TRAY_PIN_OUT_OF_FOCUS_NOTHING : 1,
    ID_TRAY_PIN_OUT_OF_FOCUS_CLOSE : 1,
    ID_TRAY_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP : 1,
    ID_TRAY_PIN_UPDATE : 1,
    ID_TRAY_PIN_UPDATE_HOVER : 1,
    ID_TRAY_PIN_UPDATE_TOP : 1,
    ID_TRAY_PIN_PAUSE_AUDIO : 1,
    ID_TRAY_PIN_PAUSE_VIDEO : 1,
    ID_TRAY_PIN_MINIMIZE_BUBBLE : 1,
    ID_TRAY_PIN_MINIMIZE_TASKBAR : 1,
    ID_TRAY_PIN_SCALING_UNTIL_RESIZED : 1,
    ID_TRAY_PIN_SCALING_USE_SETTINGS : 1,
    ID_TRAY_PIN_NAV_IMAGE_ALL : 1,
    ID_TRAY_PIN_NAV_IMAGE_CATEGORY : 1,
    ID_TRAY_PIN_NAV_VIDEO_ALL : 1,
    ID_TRAY_PIN_NAV_VIDEO_CATEGORY : 1,
    ID_TRAY_PIN_NAV_AUDIO_ALL : 1,
    ID_TRAY_PIN_NAV_AUDIO_CATEGORY : 1,
    ID_TRAY_PIN_NAV_OTHERS_ALL : 1,
    ID_TRAY_PIN_NAV_OTHERS_CATEGORY : 1,
    ID_TRAY_PIN_CTRL_RIGHT_CLICK_MENU : 1,
    // `Information` submenu rows: pin info (3) and hover info (3) are contiguous radio ranges; chrome
    // bar rows are marked individually (`MF_RADIOCHECK`), so `_NONE` sits after the panel bases; panel
    // Position (5), Horizontal (6) and Vertical (5) ranges must match `InfoPanelPosition::ALL.len()`,
    // `InfoPanelMode::ALL.len()` and `InfoPanelMode::VERTICAL.len()`.
    ID_TRAY_PIN_INFO_FILENAME_ONLY : 1,
    ID_TRAY_PIN_INFO_STANDARD : 1,
    ID_TRAY_PIN_INFO_VERBOSE : 1,
    ID_TRAY_HOVER_INFO_STANDARD : 1,
    ID_TRAY_HOVER_INFO_VERBOSE : 1,
    ID_TRAY_HOVER_INFO_EXTREMELY_DETAILED : 1,
    ID_TRAY_HOVER_CHROME_BAR : 1,
    ID_TRAY_HOVER_CHROME_BAR_TRANSPARENT : 1,
    ID_TRAY_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE : 1,
    ID_TRAY_HOVER_INFO_PANEL_POSITION_BASE : 5,
    ID_TRAY_HOVER_INFO_PANEL_HORIZONTAL_BASE : 6,
    ID_TRAY_HOVER_INFO_PANEL_VERTICAL_BASE : 5,
    ID_TRAY_HOVER_CHROME_BAR_NONE : 1,
    ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE : 1,
    ID_TRAY_PIN_SHORTCUTS_EXPLORER_ONLY : 1,
    ID_TRAY_PIN_SHORTCUTS_IN_FOCUS_ONLY : 1,
    ID_TRAY_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP : 1,
    ID_TRAY_PIN_SHORTCUTS_PRIORITIZE : 1,
    ID_TRAY_PIN_MODE_AUDIO_CAMERA_FOLLOWS : 1,
    ID_TRAY_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN : 1,

    // Trigger key & placement: `TRIGGER_DISABLE`/`TRIGGER_ENABLE` and `POSITION_FOLLOW`/`POSITION_BEST`
    // are contiguous pairs passed in this order to `CheckMenuRadioItem` (`src/shell/tray/menus.rs`).
    ID_TRAY_TRIGGER_DISABLE : 1,
    ID_TRAY_TRIGGER_ENABLE : 1,
    ID_TRAY_TRIGGER_ENABLED : 1,
    ID_TRAY_TRIGGER_AFFECT_PIN : 1,
    ID_TRAY_PRIORITIZE_KEYBOARD : 1,
    ID_TRAY_POSITION_FOLLOW : 1,
    ID_TRAY_POSITION_BEST : 1,
    ID_TRAY_BYPASS_PLACEMENT : 1,

    ID_TRAY_BROWSE_DIALOG_PREVIEW_ENABLED : 1,
    ID_TRAY_EVERYTHING_PREVIEWS : 1,
    ID_TRAY_Q_DIR_PREVIEWS : 1,
    ID_TRAY_RUSTYFILES_PREVIEWS : 1,
    ID_TRAY_ARKE_PREVIEWS : 1,
    ID_TRAY_GPUI_APP_PREVIEWS : 1,

    ID_TRAY_TYPE_IMAGES : 1,
    ID_TRAY_TYPE_VIDEOS : 1,
    ID_TRAY_TYPE_AUDIO : 1,
    ID_TRAY_TYPE_TEXT : 1,
    ID_TRAY_TYPE_EBOOK : 1,
    ID_TRAY_TYPE_ARCHIVES : 1,
    ID_TRAY_TYPE_DOCUMENT : 1,
    ID_TRAY_TYPE_VECTOR : 1,
    ID_TRAY_TYPE_FONTS : 1,
    ID_TRAY_TYPE_DESIGN : 1,
    ID_TRAY_TYPE_MODELS : 1,

    ID_TRAY_VIDEO_SUBTITLES : 1,
    ID_TRAY_VIDEO_LOOP : 1,
    ID_TRAY_AUDIO_LOOP : 1,
    ID_TRAY_VIDEO_SHUFFLE : 1,
    ID_TRAY_AUDIO_SHUFFLE : 1,
    ID_TRAY_IMAGE_SHUFFLE : 1,
    // `Image -> Apply Metadata` families: applied to a picture and listed by its details card
    // (`src/formats/metadata.rs::Settings`).
    ID_TRAY_METADATA_EXIF : 1,
    ID_TRAY_METADATA_IPTC : 1,
    ID_TRAY_METADATA_XMP : 1,
    ID_TRAY_METADATA_C2PA : 1,
    ID_TRAY_METADATA_ICC : 1,
    ID_TRAY_METADATA_MAKER_NOTES : 1,
    ID_TRAY_NORMALIZE_VOLUME : 1,
    ID_TRAY_NORMALIZE_VIDEO_VOLUME : 1,
    ID_TRAY_REMEMBER_VOLUME : 1,
    ID_TRAY_REMEMBER_VIDEO_VOLUME : 1,
    ID_TRAY_VIDEO_HW_ACCEL : 1,
    // `Performance -> Memory -> Respect Away Timer`: the away timer also gives back RAM caches, not only
    // engines (`src/app/away_flush.rs`).
    ID_TRAY_RESPECT_AWAY_TIMER : 1,
    ID_TRAY_THEME_LIGHT : 1,
    ID_TRAY_THEME_DARK : 1,
    ID_TRAY_MARKDOWN_RENDERED : 1,
    ID_TRAY_MARKDOWN_SOURCE : 1,
    ID_TRAY_RENDER_HTML : 1,
    ID_TRAY_TEXT_SHOW_EXTENSIONLESS : 1,
    ID_TRAY_TEXT_DONT_PREVIEW_SECRETS : 1,
    ID_TRAY_PDF_AUTOFOCUS : 1,
    ID_TRAY_PDF_FULL_MODE : 1,
    ID_TRAY_SOLO_PIN_MODE : 1,
    ID_TRAY_CUSTOM_PREVIEW_ENABLE : 1,
    ID_TRAY_CUSTOM_PREVIEW_EDIT : 1,

    ID_TRAY_FONT_100 : 1,
    ID_TRAY_FONT_110 : 1,
    ID_TRAY_FONT_125 : 1,
    ID_TRAY_FONT_150 : 1,
    ID_TRAY_FONT_175 : 1,
    ID_TRAY_FONT_200 : 1,
    ID_TRAY_FONT_250 : 1,
    ID_TRAY_FONT_300 : 1,
    ID_TRAY_FONT_400 : 1,
    ID_TRAY_FONT_90 : 1,
    ID_TRAY_FONT_80 : 1,
    ID_TRAY_FONT_70 : 1,

    // Engine choices: Microsoft Office is a flat radio row; `LibreOffice`/`ONLYOFFICE` (`OFFICE_PATH_ENGINES`)
    // carry their bullet on the active path row in their submenu; `ArtCraft`'s bullet is on
    // `ID_TRAY_ARTCRAFT_ENABLED` (`src/shell/tray/submenus.rs::append_office_engine_menu`).
    ID_TRAY_ENGINE_OFFICE_MS : 1,
    ID_TRAY_ARTCRAFT_ENABLED : 1,
    ID_TRAY_VIDEO_ENGINE_FALLBACK : 1,

    ID_TRAY_VIDEO_ENGINE_BASE : VIDEO_ENGINE_CHOICES.len(),
    ID_TRAY_IMAGE_BACKGROUND_BASE : BACKGROUND_CHOICES.len(),
    ID_TRAY_VECTOR_BACKGROUND_BASE : BACKGROUND_CHOICES.len(),
    ID_TRAY_FONT_BACKGROUND_BASE : BACKGROUND_CHOICES.len(),
    ID_TRAY_DESIGN_BACKGROUND_BASE : BACKGROUND_CHOICES.len(),
    ID_TRAY_DDS_BACKGROUND_BASE : DDS_BACKGROUND_CHOICES.len(),
    ID_TRAY_HTML_BACKGROUND_BASE : HTML_BACKGROUND_CHOICES.len(),
    ID_TRAY_ZOOM_BACKGROUND_BASE : ZOOM_BACKGROUND_CHOICES.len(),
    ID_TRAY_VIDEO_VOLUME_BASE : VOLUME_CHOICES.len(),
    ID_TRAY_AUDIO_VOLUME_BASE : VOLUME_CHOICES.len(),
    ID_TRAY_AUDIO_SEEK_BASE : AUDIO_SEEK_CHOICES.len(),
    ID_TRAY_PIN_MODE_AUDIO_SEEK_BASE : AUDIO_SEEK_CHOICES.len(),
    ID_TRAY_PIN_MODE_VIDEO_END_OF_FILE_BASE : PIN_END_OF_FILE_CHOICES.len(),
    ID_TRAY_PIN_MODE_AUDIO_END_OF_FILE_BASE : PIN_END_OF_FILE_CHOICES.len(),
    ID_TRAY_AVOID_BASE : AVOID_CHOICES.len(),
    ID_TRAY_DELAY_BASE : TIMING_DELAY_CHOICES_MS.len(),
    ID_TRAY_REHOVER_DELAY_BASE : TIMING_DELAY_CHOICES_MS.len(),
    ID_TRAY_SETTLING_DELAY_BASE : TIMING_DELAY_CHOICES_MS.len(),
    ID_TRAY_TICK_BASE : TICK_CHOICES_MS.len(),
    ID_TRAY_AFK_TIMER_BASE : AFK_TIMER_CHOICES_SECS.len(),
    ID_TRAY_SCALE_BASE : BITMAP_SCALE_CHOICES.len(),
    ID_TRAY_VIDEO_SCALE_BASE : BITMAP_SCALE_CHOICES.len(),
    ID_TRAY_ANIMATED_SCALE_BASE : BITMAP_SCALE_CHOICES.len(),
    ID_TRAY_AUDIO_SCALE_BASE : AUDIO_SCALE_CHOICES.len(),
    ID_TRAY_VECTOR_SCALE_BASE : DOCUMENT_SCALE_CHOICES.len(),
    ID_TRAY_EBOOK_SCALE_BASE : DOCUMENT_SCALE_CHOICES.len(),
    ID_TRAY_DOCUMENT_SCALE_BASE : DOCUMENT_SCALE_CHOICES.len(),
    ID_TRAY_FONT_SCALE_BASE : DOCUMENT_SCALE_CHOICES.len(),
    ID_TRAY_MODEL_SCALE_BASE : DOCUMENT_SCALE_CHOICES.len(),
    ID_TRAY_DESIGN_SCALE_BASE : DOCUMENT_SCALE_CHOICES.len(),
    ID_TRAY_TEXT_SCALE_BASE : DOCUMENT_SCALE_CHOICES.len(),
    ID_TRAY_IMAGE_CACHE_BASE : IMAGE_CACHE_SIZE_CHOICES_MB.len(),
    ID_TRAY_DOCUMENT_CACHE_BASE : DISK_CACHE_SIZE_CHOICES_MB.len(),
    ID_TRAY_IMAGE_DISK_CACHE_BASE : DISK_CACHE_SIZE_CHOICES_MB.len(),
    ID_TRAY_GENERAL_DISK_CACHE_BASE : DISK_CACHE_SIZE_CHOICES_MB.len(),
    ID_TRAY_DECODE_BUDGET_BASE : DECODE_BUDGET_CHOICES_GB.len(),
    ID_TRAY_ANIMATED_WEBP_BUDGET_BASE : ANIMATED_WEBP_BUDGET_CHOICES_MB.len(),
    ID_TRAY_OTHERS_CACHE_BASE : OTHERS_CACHE_SIZE_CHOICES_MB.len(),
    ID_TRAY_ENGINE_IDLE_BASE : ENGINE_IDLE_CHOICES.len(),
    ID_TRAY_WEBVIEW_IDLE_BASE : ENGINE_IDLE_CHOICES.len(),
    ID_TRAY_WEBVIEW_PDF_IDLE_BASE : ENGINE_IDLE_CHOICES.len(),
    ID_TRAY_MPV_IDLE_BASE : ENGINE_IDLE_CHOICES.len(),
    ID_TRAY_F3D_IDLE_BASE : ENGINE_IDLE_CHOICES.len(),
    ID_TRAY_CODEC_BASE : CODEC_COMMANDS,
    ID_TRAY_MPV_BASE : MPV_COMMANDS,
    ID_TRAY_FFMPEG_PATH_BASE : FFMPEG_COMMANDS,
    ID_TRAY_OFFICE_PATH_BASE : OFFICE_PATH_ENGINES.len() * OFFICE_PATH_ITEMS,
    ID_TRAY_ARTCRAFT_PATH_BASE : ART_CRAFT_ENGINES.len() * OFFICE_PATH_ITEMS,
    ID_TRAY_OFFICE_FALLBACK_BASE : OFFICE_FALLBACK_CHOICES.len(),
    ID_TRAY_INSTALL_BASE : INSTALL_COMMANDS,
    ID_TRAY_THEME_CUSTOM_BASE : MAX_TRAY_CUSTOM_THEMES,
}

pub(crate) const FONT_SIZE_CHOICES: [(u32, u16); 12] = [
    (400, ID_TRAY_FONT_400),
    (300, ID_TRAY_FONT_300),
    (250, ID_TRAY_FONT_250),
    (200, ID_TRAY_FONT_200),
    (175, ID_TRAY_FONT_175),
    (150, ID_TRAY_FONT_150),
    (125, ID_TRAY_FONT_125),
    (110, ID_TRAY_FONT_110),
    (100, ID_TRAY_FONT_100),
    (90, ID_TRAY_FONT_90),
    (80, ID_TRAY_FONT_80),
    (70, ID_TRAY_FONT_70),
];

pub(super) const TRAY_CLASS: PCWSTR = w!("RustHoverPreviewTrayClass");

pub(super) static TRAY_HWND: std::sync::atomic::AtomicIsize =
    std::sync::atomic::AtomicIsize::new(0);
pub(super) static TASKBAR_CREATED: std::sync::atomic::AtomicU32 =
    std::sync::atomic::AtomicU32::new(0);

/// Custom themes the `Theme` submenu last listed, indexed by `id - ID_TRAY_THEME_CUSTOM_BASE`
/// (`set_theme_from_menu`); menu order, empty until populated.
pub(super) static TRAY_CUSTOM_THEMES: Lazy<Mutex<Vec<TextTheme>>> =
    Lazy::new(|| Mutex::new(Vec::new()));

/// Locale codes the `Language` submenu last listed, indexed by `id - ID_TRAY_LANGUAGE_BASE`
/// (`set_language_from_menu`); menu order, empty until populated.
pub(super) static TRAY_LANGUAGES: Lazy<Mutex<Vec<String>>> = Lazy::new(|| Mutex::new(Vec::new()));
