//! Tray value setters: turn a menu item's position/id into the chosen value, write it to `CONFIG`,
//! and notify whatever else reads it.
//!
//! Most setters rebuild nothing on screen: values read per hover or frame are picked up by the
//! next hover, and state outside the file is told directly (`key_input::refresh`,
//! `custom_preview_settings::notify_*`). Backdrop and theme setters send `PreviewMessage::Refresh`
//! (repaint/recomposite the frame; engine-drawn pages pick the new backdrop up on their next show);
//! scale setters only write the file — the share is read when the next preview is placed
//! (`src/ui/preview_window/preview_scale.rs`).
//!
//! The four id-to-choice lookups (`audio_seek_at`, `avoid_mode_at`, `bitmap_scale_at`,
//! `timing_delay_at`) live here and are re-exported by `src/shell/tray/commands.rs`; tests read
//! them in `src/shell/tray/tests.rs`. The switches are in `src/shell/tray/commands/toggles.rs`; the
//! window proc (`src/shell/tray/event_loop.rs`) reaches both through `commands.rs`.
//!
//! INVARIANT: every public item is `pub(in super::super)` (= visible in `tray`), matching the
//! `pub(super)` re-exports in `src/shell/tray/commands.rs`; a re-export cannot be wider than the
//! item it names.

use super::super::ids::{
    ANIMATED_WEBP_BUDGET_CHOICES_MB, AUDIO_SEEK_CHOICES, AVOID_CHOICES, BITMAP_SCALE_CHOICES,
    DECODE_BUDGET_CHOICES_GB, DISK_CACHE_SIZE_CHOICES_MB, IMAGE_CACHE_SIZE_CHOICES_MB,
    OTHERS_CACHE_SIZE_CHOICES_MB, TICK_CHOICES_MS, TIMING_DELAY_CHOICES_MS, TRAY_CUSTOM_THEMES,
    TRAY_HWND, TRAY_LANGUAGES,
};
use super::super::submenus::{
    afk_timer_secs_at, audio_scale_at, background_at, dds_background_at, document_scale_at,
    end_of_file_at, engine_idle_at, html_background_at, zoom_background_at,
};

use crate::app::dialogs;
use crate::app::seam::{
    refresh_pin, refresh_preview, refresh_preview_types, send_preview, trim_subtitle_cache,
    PreviewMessage,
};
use crate::config::config::{
    sanitize_animated_webp_budget_mb, sanitize_decode_budget_gb, sanitize_document_cache_mb,
    sanitize_general_disk_cache_mb, sanitize_image_cache_mb, sanitize_image_disk_cache_mb,
    sanitize_others_cache_mb, sanitize_text_font_scale_percent, sanitize_tick_ms, AudioSeek,
    AvoidMode, HoverChromeBar, HoverInfoMode, InfoPanelMode, InfoPanelPosition, MarkdownMode,
    OfficeEngine, PinInfoMode, PinMinimizeTo, PinNavFileTypes, PinOutOfFocus, PinScalingMode,
    PinShortcutsMode, PreviewMode, PreviewScale, PreviewType, TextTheme, ToggleKeyTarget,
    TriggerKeyMode, VideoEngine, VOLUME_CHOICES,
};
use crate::config::{commit_config, publish_config_change, snapshot};
use crate::engines::cli_office_render;
use crate::formats::codecs;
use crate::{app::startup, CONFIG};
use std::path::{Path, PathBuf};
use std::sync::atomic::Ordering;
use windows::core::{PCWSTR, PWSTR};
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::Controls::Dialogs::{
    GetOpenFileNameW, OFN_FILEMUSTEXIST, OFN_HIDEREADONLY, OFN_PATHMUSTEXIST, OPENFILENAMEW,
};

/// `Preview Mode → Trigger Key`: hold-to-disable (`Disable`) or hold-to-enable (`Enable`) previews.
///
/// CONTRACT: writes `trigger_key_mode`, then sends `PreviewMessage::Refresh` (repaints/rebuilds the
/// preview on screen). The hook evaluates the held key each tick (`TriggerKeyMode::allows_previews`,
/// `src/shell/explorer_hook/main_loop.rs`), so the mode change applies on its next tick.
pub(in super::super) fn set_trigger_key_mode(mode: TriggerKeyMode) {
    publish_config_change(
        |config| {
            config.trigger_key_mode = mode;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Background → Image` backdrop: pictures plus every kind routed to `Backdrop::Image`
/// (`src/formats/routing.rs::backdrop_of`).
///
/// CONTRACT: writes `image_background` and sends `PreviewMessage::Refresh`. Composited frames are
/// repainted over the new backdrop (`src/ui/preview_window/paint.rs::render_layered_preview_at`
/// reads the setting live); an engine-drawn page keeps its current backdrop until its next
/// `webview_preview::show` (`engine_render.rs::engine_background`).
pub(in super::super) fn set_image_background(index: u16) {
    let Some(background) = background_at(index) else {
        return;
    };

    publish_config_change(
        |config| {
            config.image_background = background;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Preview Settings → Image → Pin Mode → Zoom Background`: the band beside a picture the wheel has
/// zoomed past its window (`zoom_background`; `ZOOM_BACKGROUND_CHOICES`, three choices, no
/// `Transparent`).
///
/// CONTRACT: writes `zoom_background` and sends `PreviewMessage::Refresh`; the pinned band reads it
/// on each paint (`src/ui/preview_window/paint.rs`). GOTCHA: used only for an opaque picture — a
/// picture with transparency keeps the picture backdrop (`pinned_band_backdrop`).
pub(in super::super) fn set_zoom_background(index: u16) {
    let Some(background) = zoom_background_at(index) else {
        return;
    };

    publish_config_change(
        |config| {
            config.zoom_background = background;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Background → Font` backdrop for font specimens.
///
/// CONTRACT: writes `font_background` and sends `PreviewMessage::Refresh`. A specimen is an
/// engine-drawn page (`MediaType::EngineFont`), which `Refresh` does not re-navigate; the backdrop
/// is read at `webview_preview::show` (`src/ui/preview_window/engine_render.rs::engine_background`)
/// and applies on the next show.
pub(in super::super) fn set_font_background(index: u16) {
    let Some(background) = background_at(index) else {
        return;
    };

    publish_config_change(
        |config| {
            config.font_background = background;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Background → HTML` backdrop for HTML pages drawn by the engine (`WebPage::Html`).
///
/// CONTRACT: writes `html_background` and sends `PreviewMessage::Refresh`; an engine-drawn page is
/// not re-navigated by `Refresh` — the backdrop is read at `webview_preview::show`
/// (`src/ui/preview_window/engine_render.rs::engine_background`) and applies on the next show.
pub(in super::super) fn set_html_background(index: u16) {
    let Some(background) = html_background_at(index) else {
        return;
    };

    publish_config_change(
        |config| {
            config.html_background = background;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Background → DDS` backdrop for textures (`MediaType::Dds`; its own setting because a texture's
/// alpha is often a mask rather than transparency; `DDS_BACKGROUND_CHOICES` offers only Black and
/// White).
///
/// CONTRACT: writes `dds_background` and sends `PreviewMessage::Refresh`; this app composites the
/// frame, so the on-screen preview is recomposited over the new backdrop.
pub(in super::super) fn set_dds_background(index: u16) {
    let Some(background) = dds_background_at(index) else {
        return;
    };

    publish_config_change(
        |config| {
            config.dds_background = background;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Background → Design` backdrop for design documents.
///
/// CONTRACT: writes `design_background` and sends `PreviewMessage::Refresh`; the design picture is
/// composited by this app (`MediaType::Design`), so the on-screen preview is recomposited over the
/// new backdrop.
pub(in super::super) fn set_design_background(index: u16) {
    let Some(background) = background_at(index) else {
        return;
    };

    publish_config_change(
        |config| {
            config.design_background = background;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Background → Vector` backdrop for vector drawings.
///
/// CONTRACT: writes `vector_background` and sends `PreviewMessage::Refresh`. A metafile/EPS preview
/// is replayed and composited by this app, so it is recomposited live; an SVG document drawn by the
/// engine (`MediaType::EngineSvg`) gets the new backdrop on its next `webview_preview::show`
/// (`src/ui/preview_window/engine_render.rs::engine_background`).
pub(in super::super) fn set_vector_background(index: u16) {
    let Some(background) = background_at(index) else {
        return;
    };

    publish_config_change(
        |config| {
            config.vector_background = background;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Theme` submenu: text theme (`Light`, `Dark`, or a custom `.tmTheme` name).
///
/// CONTRACT: writes `theme`, sends `PreviewMessage::Refresh` (a painted text hover is rebuilt from
/// its hover; a pinned text page is redrawn by `src/ui/preview_window/pointer.rs::redraw_pinned_page`),
/// then `custom_preview_settings::notify_theme_changed` so an open settings window repaints its
/// palette.
pub(in super::super) fn set_theme(theme: TextTheme) {
    publish_config_change(
        |config| {
            config.theme = theme;
        },
        &[PreviewMessage::Refresh],
    );
    crate::ui::custom_preview_settings::notify_theme_changed();
}

/// Theme picked from the `Theme` submenu's custom entries by listed index (`TRAY_CUSTOM_THEMES`,
/// filled by `src/shell/tray/menus.rs`).
///
/// CONTRACT: an out-of-range index (click that outlived its menu) is a no-op, never a wrong theme.
pub(in super::super) fn set_theme_from_menu(index: usize) {
    let theme = TRAY_CUSTOM_THEMES
        .lock()
        .ok()
        .and_then(|themes| themes.get(index).copied());

    if let Some(theme) = theme {
        set_theme(theme);
    }
}

/// `System → Language` row value: `config.language` becomes the row's code (`ja-JP`) or `system` for
/// Windows' UI language.
///
/// CONTRACT: `commit_config` then applies the locale at once from the in-memory language snapshot,
/// no file re-read (`lang::set_language`); sends `PreviewMessage::Refresh` (a pinned window repaints
/// its caption/menus/cards on paint); notifies an open settings window
/// (`custom_preview_settings::notify_language_changed`).
pub(in super::super) fn set_language(setting: String) {
    publish_config_change(
        |config| {
            config.language = setting.clone();
        },
        &[PreviewMessage::Refresh],
    );
    crate::lang::set_language(&setting);
    crate::ui::custom_preview_settings::notify_language_changed();
}

/// Language row picked by its index in `TRAY_LANGUAGES` (filled by `src/shell/tray/menus.rs` from
/// `lang::locales`).
///
/// CONTRACT: an out-of-range index (stale click) is a no-op.
pub(in super::super) fn set_language_from_menu(index: usize) {
    let code = TRAY_LANGUAGES
        .lock()
        .ok()
        .and_then(|languages| languages.get(index).cloned());

    if let Some(code) = code {
        set_language(code);
    }
}

/// `Language` submenu's first row: follow Windows' UI language again (`lang::SYSTEM` = `"system"`).
pub(in super::super) fn set_language_system() {
    set_language(crate::lang::SYSTEM.to_string());
}

/// `Open Language Folder`: create the language folder, seed `<locale>.json` when absent with the
/// locale's baked text (only `_name` when there is no baked file; never English lines;
/// `lang::seed_template` never overwrites), then open it in Explorer via `app::hand_off::open`.
/// Failure is reported by `dialogs::report_language_folder_failure`.
pub(in super::super) fn open_language_folder() {
    if let Err(reason) = crate::lang::open_folder() {
        dialogs::report_language_folder_failure(&reason);
    }
}

/// `Add Missing Keys to File`: fill keys missing or blank in the current locale's `<code>.json`
/// from baked locale over baked English, keeping every non-blank value the file holds
/// (`lang::merge_missing`). Failure is reported by `dialogs::report_language_merge_failed`.
pub(in super::super) fn merge_language_file() {
    let locale = crate::lang::resolved();

    if let Err(reason) = crate::lang::merge_missing(&locale) {
        dialogs::report_language_merge_failed(&reason);
    }
}

/// `Use Built-in Translation`: rename the current locale's `<code>.json` aside to `<code>.json.bak`
/// (`lang::use_built_in`; an existing `.bak` is replaced) and clear the override so baked text
/// answers for every key. Failure is reported by `dialogs::report_language_use_builtin_failed`.
pub(in super::super) fn use_builtin_language() {
    let locale = crate::lang::resolved();

    if let Err(reason) = crate::lang::use_built_in(&locale) {
        dialogs::report_language_use_builtin_failed(&reason);
    }
}

/// `Reset to Recommended Settings…`: restore every default via `AppConfig::reset_to_recommended`,
/// which keeps extension lists, custom presets, `excluded_extensions`, `run_as_administrator` and
/// `is_first_run`.
///
/// ORDER: confirm dialog (`dialogs::confirm_reset_settings`, listing
/// `settings_apart_from_recommended`, the same diff the row's enablement uses) -> `commit_config`
/// with `reset_to_recommended` -> sync the startup entry -> `StopEngines` if the Office document kind
/// is off -> `refresh_preview_types` -> `refresh_preview` -> re-apply `language` and notify the
/// settings window (`notify_language_changed`, `notify_theme_changed`).
pub(in super::super) fn reset_settings_from_tray() {
    let changes = snapshot().settings_apart_from_recommended();

    if !dialogs::confirm_reset_settings(&changes) {
        return;
    }

    let (run_at_startup, doc_enabled) = commit_config(|config| {
        config.reset_to_recommended();
        (
            config.run_at_startup,
            PreviewType::Document.enabled_in(config),
        )
    });

    // The registry is the truth and the config is the record of the choice (same rule as
    // `toggles::toggle_startup`): a reset that turns startup back on writes the entry so machine
    // and file agree.
    if run_at_startup != startup::is_startup_enabled() {
        let outcome = if run_at_startup {
            startup::enable_startup()
        } else {
            startup::disable_startup()
        };

        // GOTCHA: the file keeps what the machine actually holds, not what the reset asked for
        // (see `toggles::toggle_startup`); a refused write is reported to the user.
        let held = startup::is_startup_enabled();
        if held != run_at_startup {
            commit_config(|config| {
                config.run_at_startup = held;
            });
        }

        if !outcome.settled() {
            dialogs::report_startup_failure(outcome);
        }
    }

    // GOTCHA: `reset_to_recommended` restores `document_preview_enabled = true` (default), so
    // this branch is defensive; if hit, it asks the preview process to end its Office engines,
    // the same ask `toggles::toggle_preview_type(Document)` makes (`PreviewMessage::StopEngines`).
    if !doc_enabled {
        send_preview(PreviewMessage::StopEngines);
    }

    refresh_preview_types();
    refresh_preview();
    // The reset put `language` back to `system` (Windows' language) along with every other
    // setting, so re-apply it from the file as it now stands.
    let language = snapshot().language;
    crate::lang::set_language(&language);
    crate::ui::custom_preview_settings::notify_language_changed();
    crate::ui::custom_preview_settings::notify_theme_changed();
}

/// `Reset Extension Lists…`: restore every extension list to this build's built-in list
/// (`AppConfig::reset_extension_lists`); all other settings and presets stay untouched.
///
/// CONTRACT: confirm dialog (`dialogs::confirm_reset_lists`) -> `publish_config_change` with
/// `RefreshTypes` then `Refresh`. GOTCHA: `lists_apart_from_built_in` also names `[custom:*]`
/// sections although reset only replaces `LIST` rows
/// (`src/config/config/settings_io.rs::lists_apart_from_built_in`).
pub(in super::super) fn reset_lists_from_tray() {
    let sections = snapshot().lists_apart_from_built_in();

    if !dialogs::confirm_reset_lists(&sections) {
        return;
    }

    publish_config_change(
        |config| {
            config.reset_extension_lists();
        },
        &[PreviewMessage::RefreshTypes, PreviewMessage::Refresh],
    );
}

/// `Engine → MPV TTL` (`video_engine_idle`): how long the hover film's resident mpv is kept between
/// hovers (`src/ui/preview_window/mpv_resident.rs`).
///
/// CONTRACT: nothing on screen is rebuilt. `mpv_resident::tick` (preview tick) reads the setting
/// live and reaps only a standby resident (`mpv_resident::the_resident_may_be_reaped`); a serving or
/// pin-owned resident is never reaped.
pub(in super::super) fn set_mpv_engine_idle(index: u16) {
    let Some(idle) = engine_idle_at(index) else {
        return;
    };

    commit_config(|config| {
        config.video_engine_idle = idle;
    });
}

/// `Engine → Office Engine TTL` (`office_engine_idle`): kept-engine TTL shared by Microsoft Office
/// (`src/engines/office_render/engines.rs::engine_idle`) and LibreOffice
/// (`src/engines/libreoffice_render.rs::kept_idle`; `Seconds(0)` = no kept engine, one launch per
/// document).
///
/// CONTRACT: nothing on screen is rebuilt. `commit_config` sends `ConfigChanged`, whose reload wakes
/// the Office worker (`apply_config_reload_diff` -> `office_render::wake`) so it re-evaluates its
/// next idle deadline; kept engines wait on that deadline, not on a poll.
pub(in super::super) fn set_office_engine_idle(index: u16) {
    let Some(idle) = engine_idle_at(index) else {
        return;
    };

    commit_config(|config| {
        config.office_engine_idle = idle;
    });
}

/// `Engine → Office Engine`: which engine draws Office documents (`OfficeEngine`: `MicrosoftOffice`,
/// `LibreOffice`, `OnlyOffice`, the ArtCraft trio members; `ArtCraft` expands per document family in
/// `src/formats/office_formats.rs::for_document`).
///
/// CONTRACT: latched at preview build (`src/config/config/engines_in_effect.rs::latch_engines` via
/// `video_hw.rs::latch_engines_for_the_preview`); an already-up document keeps the engine/page it was
/// built with, and the next hover or newly shown pinned file uses the new choice.
/// GOTCHA: the choice is not read live by later resize/step/page questions; `engines_in_effect`
/// exists because live reads switched engines mid-preview.
/// CONTRACT: sends `PreviewMessage::StopEngines` only when `engine != MicrosoftOffice`; that ends
/// this app's owned Word/Excel/PowerPoint processes (`office_render::worker::stop_engines` ->
/// `end_owned_office`), never an attached user instance and never LibreOffice/CLI engines.
pub(in super::super) fn set_office_engine(engine: OfficeEngine) {
    commit_config(|config| {
        config.office_engine = engine;
    });

    if engine != OfficeEngine::MicrosoftOffice {
        send_preview(PreviewMessage::StopEngines);
    }
}

/// `Engine → Office Engine` path row for an engine with a program of its own: `None` clears the
/// manual path (empty string = detected program; see `sanitize_program_path`), `Some(path)` sets it.
/// Guard accepts `LibreOffice`, `OnlyOffice`, `WordCraft`; the tray's `OFFICE_PATH_ENGINES` rows are
/// LibreOffice and ONLYOFFICE (`src/shell/tray/ids.rs::OFFICE_PATH_ENGINES`), built by
/// `src/shell/tray/submenus.rs::append_office_path_menu`; WordCraft's path rows are built by
/// `src/shell/tray/submenus.rs::append_artcraft_path_menu` and route through
/// `set_artcraft_engine_path`.
///
/// CONTRACT: also sets `office_engine = engine` (picking a path row picks the engine) and sends
/// `PreviewMessage::StopEngines`; nothing on screen is rebuilt (see `set_office_engine`).
pub(in super::super) fn set_office_engine_path(engine: OfficeEngine, path: Option<&Path>) {
    if !matches!(
        engine,
        OfficeEngine::LibreOffice | OfficeEngine::OnlyOffice | OfficeEngine::WordCraft
    ) {
        return;
    }

    let chosen = path.map(|path| path.to_string_lossy().into_owned());

    publish_config_change(
        |config| {
            config.office_engine = engine;
            match engine {
                OfficeEngine::LibreOffice => {
                    config.libreoffice_path = chosen.unwrap_or_default();
                }
                OfficeEngine::OnlyOffice => {
                    config.onlyoffice_path = chosen.unwrap_or_default();
                }
                OfficeEngine::WordCraft => {
                    config.wordcraft_path = chosen.unwrap_or_default();
                }
                _ => {}
            }
        },
        &[PreviewMessage::StopEngines],
    );
}

/// `Engine → Office Engine` picker row: `pick_program(engine)` then
/// `set_office_engine_path(engine, Some(&path))`; cancel is a no-op.
pub(in super::super) fn browse_office_engine_path(engine: OfficeEngine) {
    let Some(path) = pick_program(engine) else {
        return;
    };

    set_office_engine_path(engine, Some(&path));
}

/// ArtCraft member path row (`WordCraft`, `GridCraft`, `DeckCraft`): `None` clears the manual path
/// (detected program), `Some(path)` sets it; other engines are ignored.
///
/// CONTRACT: sets only the member's path field and does NOT change `office_engine` — the trio is
/// selected solely by `ID_TRAY_ARTCRAFT_ENABLED` -> `set_office_engine(OfficeEngine::ArtCraft)`
/// (`src/shell/tray/event_loop.rs`). Sends `PreviewMessage::StopEngines`; nothing on screen is
/// rebuilt.
pub(in super::super) fn set_artcraft_engine_path(engine: OfficeEngine, path: Option<&Path>) {
    if !matches!(
        engine,
        OfficeEngine::WordCraft | OfficeEngine::GridCraft | OfficeEngine::DeckCraft
    ) {
        return;
    }

    let chosen = path.map(|path| path.to_string_lossy().into_owned());

    publish_config_change(
        |config| match engine {
            OfficeEngine::WordCraft => {
                config.wordcraft_path = chosen.unwrap_or_default();
            }
            OfficeEngine::GridCraft => {
                config.gridcraft_path = chosen.unwrap_or_default();
            }
            OfficeEngine::DeckCraft => {
                config.deckcraft_path = chosen.unwrap_or_default();
            }
            _ => {}
        },
        &[PreviewMessage::StopEngines],
    );
}

/// ArtCraft member picker row: `pick_program(engine)` then
/// `set_artcraft_engine_path(engine, Some(&path))`; cancel is a no-op.
pub(in super::super) fn browse_artcraft_engine_path(engine: OfficeEngine) {
    let Some(path) = pick_program(engine) else {
        return;
    };

    set_artcraft_engine_path(engine, Some(&path));
}

/// Program the picker dialog starts at: `libreoffice_render::program` for LibreOffice,
/// `cli_office_render::program` for the CLI engines (ONLYOFFICE and the ArtCraft members); the title
/// names the engine via `OfficeEngine::label`.
fn pick_program(engine: OfficeEngine) -> Option<PathBuf> {
    let current = match engine {
        OfficeEngine::LibreOffice => crate::engines::libreoffice_render::program(),
        _ => cli_office_render::program(engine),
    };
    let title = format!("Choose the program {} runs", engine.label());

    pick_program_file(current, &title)
}

/// `GetOpenFileNameW` dialog for an `.exe`, pre-filled with `current` when given.
/// UNIT: `buffer` is `32 * 1024` UTF-16 code units passed as `nMaxFile`; `hwndOwner` is `TRAY_HWND`.
/// Returns `None` on cancel; the picked path is the NUL-terminated prefix of `buffer`.
fn pick_program_file(current: Option<PathBuf>, title: &str) -> Option<PathBuf> {
    let mut buffer = vec![0u16; 32 * 1024];

    if let Some(current) = current {
        for (slot, unit) in buffer
            .iter_mut()
            .zip(current.to_string_lossy().encode_utf16())
        {
            *slot = unit;
        }
    }

    let filter: Vec<u16> = "Programs (*.exe)\0*.exe\0All files (*.*)\0*.*\0\0"
        .encode_utf16()
        .collect();
    let title: Vec<u16> = title.encode_utf16().chain(std::iter::once(0)).collect();

    let mut dialog = OPENFILENAMEW {
        lStructSize: std::mem::size_of::<OPENFILENAMEW>() as u32,
        hwndOwner: HWND(TRAY_HWND.load(Ordering::Acquire) as *mut core::ffi::c_void),
        lpstrFilter: PCWSTR(filter.as_ptr()),
        lpstrFile: PWSTR(buffer.as_mut_ptr()),
        nMaxFile: buffer.len() as u32,
        lpstrTitle: PCWSTR(title.as_ptr()),
        Flags: OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY,
        ..Default::default()
    };

    // SAFETY: `dialog` is a live local with `lStructSize` set; `filter`, `title` and `buffer`
    // are live UTF-16 buffers for the duration of the call.
    if unsafe { GetOpenFileNameW(&mut dialog) }.as_bool() {
        let length = buffer.iter().position(|unit| *unit == 0).unwrap_or(0);
        return Some(PathBuf::from(String::from_utf16_lossy(&buffer[..length])));
    }

    None
}

/// `Engine → Video Engine`: which player decodes a film (`VideoEngine`: `Best`, `Mpv`, `Ffmpeg`,
/// `Native`, `Hybrid`; resolution rule in `video_hw.rs::resolve_video_engine`).
///
/// CONTRACT: latched at preview build (`src/config/config/engines_in_effect.rs::latch_engines`); an
/// already-playing film keeps its player, the next hover or newly shown pinned file uses the new
/// choice.
/// GOTCHA: the geometry probe cache is dropped at the next latch
/// (`video_hw.rs::latch_engines_for_the_preview` -> `video_probe.rs::forget_video_geometry`), not
/// here, because FFprobe geometry differs from media-engine geometry and the on-screen preview is
/// still placed by the geometry it was built under.
pub(in super::super) fn set_video_engine(engine: VideoEngine) {
    commit_config(|config| {
        config.video_engine = engine;
    });
}

/// `Engine → Video Engine → MPV` install row, by index into `codecs::mpv_installs()` (re-queried at
/// click so menu and click use the same list and order;
/// `src/shell/tray/submenus.rs::append_video_path_menu`).
///
/// CONTRACT: an out-of-range index (machine changed since the menu opened) writes nothing;
/// otherwise sets `video_engine = Mpv` and `mpv_path = install` (the `event_loop.rs` click arm
/// subtracts the `Not detected` row via `video_path_row_offset`). Picking a row picks the engine.
/// Nothing on screen is rebuilt; the next launch reads the setting.
pub(in super::super) fn set_mpv_path(index: u16) {
    let installs = codecs::mpv_installs();

    let Some(install) = installs.get(index as usize) else {
        return;
    };

    commit_config(|config| {
        config.video_engine = VideoEngine::Mpv;
        config.mpv_path = install.to_string_lossy().into_owned();
    });
}

/// `Engine → Video Engine → FFmpeg` install row, by index into `codecs::ffmpeg_installs()`
/// (re-queried at click, same list and order as the menu).
///
/// CONTRACT: an out-of-range index writes nothing; a hit sets `video_engine = Ffmpeg` and
/// `ffmpeg_path = install` (an `ffplay.exe` path). Nothing on screen is rebuilt.
pub(in super::super) fn set_ffmpeg_path(index: u16) {
    let installs = codecs::ffmpeg_installs();

    let Some(install) = installs.get(index as usize) else {
        return;
    };

    commit_config(|config| {
        config.video_engine = VideoEngine::Ffmpeg;
        config.ffmpeg_path = install.to_string_lossy().into_owned();
    });
}

/// `Engine → Video Engine → MPV` picker row: file dialog pre-filled with the resolved current mpv
/// (`codecs::resolve_mpv` over `codecs::mpv_installs`), then commits `video_engine = Mpv` and
/// `mpv_path = picked`. A picked `mpv.exe` is the whole answer (launch resolves `mpv_path` directly).
/// Cancel is a no-op.
pub(in super::super) fn browse_mpv_path() {
    let current = {
        let config = snapshot();
        let chosen =
            (!config.mpv_path.trim().is_empty()).then(|| PathBuf::from(config.mpv_path.trim()));
        codecs::resolve_mpv(chosen.as_deref(), &codecs::mpv_installs())
    };

    let Some(path) = pick_program_file(current, "Choose the mpv.exe a film is played by") else {
        return;
    };

    commit_config(|config| {
        config.video_engine = VideoEngine::Mpv;
        config.mpv_path = path.to_string_lossy().into_owned();
    });
}

/// `Engine → Video Engine → FFmpeg` picker row: file dialog (start at `codecs::ffplay_program`)
/// accepts any of `ffmpeg.exe`/`ffplay.exe`/`ffprobe.exe`; `codecs::ffmpeg_installation_of` accepts
/// the folder only when all three exist and returns its `ffplay.exe`, otherwise
/// `dialogs::report_ffmpeg_folder_incomplete` is shown. On acceptance commits
/// `video_engine = Ffmpeg` and `ffmpeg_path = install`. Cancel is a no-op.
pub(in super::super) fn browse_ffmpeg_path() {
    let Some(path) = pick_program_file(
        codecs::ffplay_program(),
        "Choose ffmpeg.exe, ffplay.exe or ffprobe.exe",
    ) else {
        return;
    };

    let Some(install) = codecs::ffmpeg_installation_of(&path) else {
        dialogs::report_ffmpeg_folder_incomplete();
        return;
    };

    commit_config(|config| {
        config.video_engine = VideoEngine::Ffmpeg;
        config.ffmpeg_path = install.to_string_lossy().into_owned();
    });
}

/// `Engine → WebView2 TTL` (`webview_idle`): how long the kept hover browser engine is kept
/// (`src/engines/webview_preview/engine.rs::idle_time_left`; `EngineIdle::Away` uses the AFK timer).
///
/// CONTRACT: nothing on screen is rebuilt. The engine thread waits on its TTL deadline; the
/// `ConfigChanged` reload wakes it (`apply_config_reload_diff` -> `webview_preview::wake`,
/// `Command::Wake`) so a changed TTL re-arms the deadline.
pub(in super::super) fn set_webview_idle(index: u16) {
    let Some(idle) = engine_idle_at(index) else {
        return;
    };

    commit_config(|config| {
        config.webview_idle = idle;
    });
}

/// `Engine → WebView2 PDF TTL` (`webview_pdf_idle`): how long the WebView2 environment behind a
/// pinned PDF viewer is kept after the last pin's viewer closes (`src/engines/pdf_viewer.rs`,
/// `warm_time_left`; `Away` uses the AFK timer).
///
/// CONTRACT: nothing on screen is rebuilt. The viewer thread waits on its deadline; the
/// `ConfigChanged` reload wakes it (`apply_config_reload_diff` -> `pdf_viewer::wake`, `Command::Wake`)
/// so a changed TTL re-arms the deadline.
pub(in super::super) fn set_webview_pdf_idle(index: u16) {
    let Some(idle) = engine_idle_at(index) else {
        return;
    };

    commit_config(|config| {
        config.webview_pdf_idle = idle;
    });
}

/// `Engine → F3D TTL` (`f3d_idle`): how long a hover's f3d viewer is kept warm after the hover ends
/// (`src/ui/preview_window/hover_film_host.rs::the_ttl`; `Away` uses the AFK timer, `Seconds(0)` lets
/// it go when the hover ends, `Indefinite` never).
///
/// CONTRACT: nothing on screen is rebuilt; the preview tick reads the setting live
/// (`hover_film_host::tick_the_warm_model`, called from `src/ui/preview_window/event_loop.rs`).
pub(in super::super) fn set_f3d_idle(index: u16) {
    let Some(idle) = engine_idle_at(index) else {
        return;
    };

    commit_config(|config| {
        config.f3d_idle = idle;
    });
}

/// `Engine → Away Timer` (`afk_timer_seconds`): idle threshold for engines set to `EngineIdle::Away`
/// (`src/app/afk.rs::engine_is_idle`; also gates the away flush in `src/app/away_flush.rs`).
///
/// CONTRACT: nothing on screen is rebuilt; the setting is read live at each check, and the
/// `ConfigChanged` reload wakes `office_render::wake`, `webview_preview::wake` and
/// `pdf_viewer::wake` (`apply_config_reload_diff`) to re-arm their idle deadlines.
pub(in super::super) fn set_afk_timer(index: u16) {
    let Some(seconds) = afk_timer_secs_at(index) else {
        return;
    };

    commit_config(|config| {
        config.afk_timer_seconds = seconds;
    });
}

/// Choice at `index` in `choices`, or `None` past the last size the menu offered.
fn cache_size_at(index: u16, choices: &[u32]) -> Option<u32> {
    choices.get(index as usize).copied()
}

/// `Performance → Memory → Image` decoded-image cache budget (`image_cache_mb`).
///
/// CONTRACT: sanitized by `sanitize_image_cache_mb` (clamped `0..=MAX_IMAGE_CACHE_MB`; `0` disables
/// the cache). Sends `PreviewMessage::TrimCaches` -> `requests.rs::trim_caches` frees over-budget
/// frames now; on-screen previews are not rebuilt (they draw the frame they loaded).
pub(in super::super) fn set_image_cache_mb(index: u16) {
    let Some(megabytes) = cache_size_at(index, &IMAGE_CACHE_SIZE_CHOICES_MB) else {
        return;
    };

    publish_config_change(
        |config| {
            config.image_cache_mb = sanitize_image_cache_mb(megabytes);
        },
        &[PreviewMessage::TrimCaches],
    );
}

/// `Performance → Disk Cache → Document` on-disk page cache budget (`document_cache_mb`).
///
/// CONTRACT: sanitized by `sanitize_document_cache_mb` (clamped; `0` keeps no pages between hovers,
/// the hover that asks is still drawn). Sends `PreviewMessage::TrimCaches` -> trims the disk cache
/// now; nothing on screen is rebuilt.
pub(in super::super) fn set_document_cache_mb(index: u16) {
    let Some(megabytes) = cache_size_at(index, &DISK_CACHE_SIZE_CHOICES_MB) else {
        return;
    };

    publish_config_change(
        |config| {
            config.document_cache_mb = sanitize_document_cache_mb(megabytes);
        },
        &[PreviewMessage::TrimCaches],
    );
}

/// `Performance → Disk Cache → Image` on-disk developed-PNG cache budget (`image_disk_cache_mb`).
///
/// CONTRACT: sanitized by `sanitize_image_disk_cache_mb` (clamped; `0` keeps nothing between hovers,
/// the next hover re-develops). Sends `PreviewMessage::TrimCaches` -> trims now; nothing on screen
/// is rebuilt.
pub(in super::super) fn set_image_disk_cache_mb(index: u16) {
    let Some(megabytes) = cache_size_at(index, &DISK_CACHE_SIZE_CHOICES_MB) else {
        return;
    };

    publish_config_change(
        |config| {
            config.image_disk_cache_mb = sanitize_image_disk_cache_mb(megabytes);
        },
        &[PreviewMessage::TrimCaches],
    );
}

/// `Performance → Disk Cache → General` budget (`general_disk_cache_mb`) shared by a film's
/// extracted subtitle folders (`subtitle_files::trim_now`) and the audio-track disk memo
/// (`src/readers/audio_track/disk.rs`).
///
/// CONTRACT: sanitized by `sanitize_general_disk_cache_mb`. `0` skips subtitle extraction entirely
/// (embedded-subtitle films play without subtitles) rather than streaming the film. Calls
/// `trim_subtitle_cache()` directly (no `PreviewMessage::TrimCaches`); nothing on screen is rebuilt.
pub(in super::super) fn set_general_disk_cache_mb(index: u16) {
    let Some(megabytes) = cache_size_at(index, &DISK_CACHE_SIZE_CHOICES_MB) else {
        return;
    };

    commit_config(|config| {
        config.general_disk_cache_mb = sanitize_general_disk_cache_mb(megabytes);
    });

    trim_subtitle_cache();
}

/// `Performance → Memory → Decode Budget` (`decode_budget_gb`): per-hover decode/read ceiling.
/// UNIT: gigabytes; `sanitize_decode_budget_gb` maps non-finite/`<= 0` to default `1.0` and clamps
/// `0.25..=64.0`; `decode_budget_bytes()` re-reads `CONFIG` on every call.
///
/// CONTRACT: nothing on screen is rebuilt; the next decode/read uses the new ceiling.
pub(in super::super) fn set_decode_budget_gb(index: u16) {
    let Some(gigabytes) = DECODE_BUDGET_CHOICES_GB.get(index as usize).copied() else {
        return;
    };

    commit_config(|config| {
        config.decode_budget_gb = sanitize_decode_budget_gb(gigabytes);
    });
}

/// `Performance → Memory → Animated Image` (`animated_webp_budget_mb`): room a pinned animated
/// picture's held frame run may take, shared by the player's own retained run and `pin_index`
/// (`media_data.rs::retained_room`, `pin_index.rs::index_room`).
///
/// CONTRACT: `sanitize_animated_webp_budget_mb` maps `0` to default `512` and clamps `64..=8192`.
/// Read live (`animated_webp_budget_bytes`) at pin take-up and index start; nothing on screen is
/// rebuilt.
pub(in super::super) fn set_animated_webp_budget_mb(index: u16) {
    let Some(megabytes) = ANIMATED_WEBP_BUDGET_CHOICES_MB.get(index as usize).copied() else {
        return;
    };

    commit_config(|config| {
        config.animated_webp_budget_mb = sanitize_animated_webp_budget_mb(megabytes);
    });
}

/// `Performance → Memory → Others` (`others_cache_mb`): byte budget shared by parsed text
/// documents, archive/listing texts and the ImageMagick developed picture (`src/others_cache.rs`).
///
/// CONTRACT: sanitized by `sanitize_others_cache_mb` (`0` disables the cache). Unlike the decode and
/// animated-image budgets it sends `PreviewMessage::TrimCaches` (`others_cache::trim`), so a lowered
/// budget evicts over-budget entries immediately; nothing on screen is rebuilt.
pub(in super::super) fn set_others_cache_mb(index: u16) {
    let Some(megabytes) = OTHERS_CACHE_SIZE_CHOICES_MB.get(index as usize).copied() else {
        return;
    };

    publish_config_change(
        |config| {
            config.others_cache_mb = sanitize_others_cache_mb(megabytes);
        },
        &[PreviewMessage::TrimCaches],
    );
}

/// `Text → Font Size`: text preview font size. UNIT: percent, sanitized by
/// `sanitize_text_font_scale_percent` (`0` -> default `125`; else clamped `1..=1000`).
///
/// CONTRACT: sends `PreviewMessage::TrayTextSize { percent }` (redraws a pinned text page at that
/// size, `pointer.rs::redraw_pinned_page`) then `Refresh` (rebuilds a hovered text preview at the new
/// configured size).
pub(in super::super) fn set_text_font_scale(percent: u32) {
    let percent = sanitize_text_font_scale_percent(percent);
    publish_config_change(
        |config| {
            config.text_font_scale_percent = percent;
        },
        &[
            PreviewMessage::TrayTextSize { percent },
            PreviewMessage::Refresh,
        ],
    );
}

/// `Preview Settings → Text → Markdown`: `Rendered` or `Source` for text previews.
///
/// CONTRACT: writes `markdown_mode` and sends `PreviewMessage::Refresh`; a painted text hover is
/// rebuilt from its hover and a pinned text page is redrawn (`pointer.rs::redraw_pinned_page`).
pub(in super::super) fn set_markdown_mode(mode: MarkdownMode) {
    publish_config_change(
        |config| {
            config.markdown_mode = mode;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Navigation → Image` walk mode: `All` (every previewable file) or `Category` (only files of the
/// pinned file's `NavCategory`; `PinNavFileTypes`).
///
/// CONTRACT: nothing on screen is rebuilt. Each step is planned with the live config
/// (`pin_walk.rs::answer_pin_job` re-lists the folder), so the next step of a pin already up uses the
/// new setting; a pin with no folder to walk steps nothing either way. Mirrored by
/// `set_pin_nav_video`, `set_pin_nav_audio` and `set_pin_nav_others` for the other anchors.
pub(in super::super) fn set_pin_nav_image(mode: PinNavFileTypes) {
    commit_config(|config| {
        config.pin_nav_image = mode;
    });
}

/// `Navigation → Video` walk mode; same contract as `set_pin_nav_image`.
pub(in super::super) fn set_pin_nav_video(mode: PinNavFileTypes) {
    commit_config(|config| {
        config.pin_nav_video = mode;
    });
}

/// `Navigation → Audio` walk mode; same contract as `set_pin_nav_image`.
/// GOTCHA: while the sound's playlist band is open the walk is forced `Category`
/// (`src/ui/preview_window/pin_navigation.rs::nav_mode_for`).
pub(in super::super) fn set_pin_nav_audio(mode: PinNavFileTypes) {
    commit_config(|config| {
        config.pin_nav_audio = mode;
    });
}

/// `Navigation → Others` walk mode; same contract as `set_pin_nav_image`.
pub(in super::super) fn set_pin_nav_others(mode: PinNavFileTypes) {
    commit_config(|config| {
        config.pin_nav_others = mode;
    });
}

/// `Pin Mode → Minimize`: where a minimized pin goes — `Bubble` (round draggable bubble on the
/// desktop) or `Taskbar` (the app's taskbar stand-in button; `PinMinimizeTo`).
///
/// CONTRACT: read when the minimize button is pressed (`pin_bubble.rs::collapse_pin` ->
/// `pin_minimize_to()`); nothing on screen changes and a pin already away stays where it was put.
pub(in super::super) fn set_pin_minimize_to(target: PinMinimizeTo) {
    commit_config(|config| {
        config.pin_minimize_to = target;
    });
}

/// `Information → Verbosity → Pin Mode` (`pin_info_mode`): how much a pinned caption says after the
/// file name.
///
/// CONTRACT: read on every caption paint (`pin_info.rs::current_pin_info_mode`); a pin already up
/// needs no rebuild — `Refresh` calls `refresh_pin_info()` (reads newly owed verbose facts) and
/// repaints (`src/ui/preview_window/event_loop.rs` Refresh arm).
pub(in super::super) fn set_pin_info_mode(mode: PinInfoMode) {
    publish_config_change(
        |config| {
            config.pin_info_mode = mode;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Information → Verbosity → Hover Preview` (`hover_info_mode`): how much a hover chrome bar says
/// after the file name.
///
/// CONTRACT: read when hover facts are captured (`hover_facts.rs`) and diffed on config reload
/// (`apply_config_reload_diff`: `hover_presentation_changed` replays the hover on screen), plus
/// `Refresh`. A persistent pinned info panel follows it when `Persist in Pin Mode` is on
/// (`pin_info.rs::current_pin_info_panel_mode`).
pub(in super::super) fn set_hover_info_mode(mode: HoverInfoMode) {
    publish_config_change(
        |config| {
            config.hover_info_mode = mode;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Information → Chrome Bar`: hover chrome style — `ChromeBar` (opaque title bar above, media scaled
/// to fit below), `ChromeBarTransparent` (translucent overlay, media not shrunk), `InfoPanel` (panel
/// beside/around the preview), `None`.
///
/// CONTRACT: sends `PreviewMessage::Refresh`; the reload diff (`hover_presentation_changed`) replays
/// a hover whose bar or layout changed.
pub(in super::super) fn set_hover_chrome_bar(bar: HoverChromeBar) {
    publish_config_change(
        |config| {
            config.hover_chrome_bar = bar;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Information → Info Panel → Position`: side of the preview the hover info panel takes; also sets
/// `hover_chrome_bar = InfoPanel` so the panel is on.
///
/// CONTRACT: sends `PreviewMessage::Refresh`; the reload diff replays a hover and repaints a
/// persistent pin (`hover_presentation_changed`).
pub(in super::super) fn set_hover_info_panel_position(position: InfoPanelPosition) {
    publish_config_change(
        |config| {
            config.hover_chrome_bar = HoverChromeBar::InfoPanel;
            config.hover_info_panel_position = position;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Information → Info Panel → Columns → Horizontal/Vertical`: `InfoPanelMode` arrangement for the
/// chosen side; a vertical pick applies `InfoPanelMode::for_vertical()` (`SingleLine` -> `OneColumn`).
/// Also sets `hover_chrome_bar = InfoPanel` so the panel is on. Sends `PreviewMessage::Refresh`.
pub(in super::super) fn set_hover_info_panel_mode(horizontal: bool, mode: InfoPanelMode) {
    publish_config_change(
        |config| {
            config.hover_chrome_bar = HoverChromeBar::InfoPanel;
            if horizontal {
                config.hover_info_panel_horizontal = mode;
            } else {
                config.hover_info_panel_vertical = mode.for_vertical();
            }
        },
        &[PreviewMessage::Refresh],
    );
}

/// `Pin Mode → Shortcuts`: which radio answer is in force — `Global` (`Global Mode`),
/// `ExplorerOnly` (`Explorer Only`) or `InFocusOnly` (`In-Focus Only`; `PinShortcutsMode`).
///
/// CONTRACT: keeps the legacy mirrors `pin_shortcuts_global_mode` and `pin_shortcuts_explorer_only`
/// in step so `AppConfig::pin_shortcuts_mode_in_force()` and older readers agree. Then
/// `key_input::refresh()` rebinds the hook's pin/toggle chords from the new config. The mode is read
/// at the press on the preview loop (`pin_lifecycle.rs::pin_shortcuts_mode`), so a pin already up
/// answers its next press the new way.
pub(in super::super) fn set_pin_shortcuts_mode(mode: PinShortcutsMode) {
    commit_config(|config| {
        config.pin_shortcuts_mode = mode;
        config.pin_shortcuts_global_mode = mode == PinShortcutsMode::Global;
        config.pin_shortcuts_explorer_only = mode == PinShortcutsMode::ExplorerOnly;
    });
    crate::shell::key_input::refresh();
}

/// `Pin Mode → Shortcuts → Global Mode`: pin key answers an unfocused pin from anywhere on the
/// desktop (`set_pin_shortcuts_mode(PinShortcutsMode::Global)`).
pub(in super::super) fn set_pin_shortcuts_global_mode() {
    set_pin_shortcuts_mode(PinShortcutsMode::Global);
}

/// `Pin Mode → Shortcuts → Explorer Only`: pin key answers an unfocused pin only while Explorer or
/// another supported listing is in the foreground (`PinShortcutsMode::ExplorerOnly`).
pub(in super::super) fn set_pin_shortcuts_explorer_only() {
    set_pin_shortcuts_mode(PinShortcutsMode::ExplorerOnly);
}

/// `Pin Mode → Shortcuts → In-Focus Only`: pin key answers a standing pin only while the pin or its
/// bubble holds the keyboard, or a foreground listing's file view holds a followed focused item —
/// never its chrome or an empty folder (`PinShortcutsMode::InFocusOnly`).
pub(in super::super) fn set_pin_shortcuts_in_focus_only() {
    set_pin_shortcuts_mode(PinShortcutsMode::InFocusOnly);
}

/// `Pin Mode → Out of Focus`: what a pin does when it loses focus — `Nothing` or `Close`
/// (`PinOutOfFocus`).
///
/// CONTRACT: read by the preview loop each tick when handling a focus loss
/// (`pin_lifecycle.rs::pin_out_of_focus`); nothing on screen changes and a focus already lost is not
/// replayed against the change.
pub(in super::super) fn set_pin_out_of_focus(choice: PinOutOfFocus) {
    commit_config(|config| {
        config.pin_out_of_focus = choice;
    });
}

/// `Pin Mode → Scaling`: `UntilResized` keeps the pin's size bound across swaps; `UseScalingSettings`
/// drops the bound and re-fits each file from its kind's scaling setting (`PinScalingMode`).
///
/// CONTRACT: read at pin take-up (`src/ui/preview_window/pin_install.rs`) and swap
/// (`pin_swap.rs::pin_swap_space_for`); nothing on screen is rebuilt for a pin already up.
pub(in super::super) fn set_pin_scaling_mode(mode: PinScalingMode) {
    commit_config(|config| {
        config.pin_scaling_mode = mode;
    });
}

/// `Preview Mode`: what this run may show — `Both`, `HoverPromotion` (hovers; pins only by promoting a
/// live/settled hover, no cold press), `HoverOnly`, `PinOnly` (`PreviewMode`).
///
/// CONTRACT: also re-enables both toggle gates (`preview_enabled = true`, `pin_enabled = true`) — a
/// gate left off under the old mode would silently disable half of the new mode with no visible
/// switch. ORDER: `commit_config` -> `key_input::refresh()` (hook's pin/toggle chords carry the
/// gate) -> `refresh_pin()` (`PreviewMessage::PinChanged`: a standing pin whose invocation gate now
/// fails is ended; nothing else would take it down).
pub(in super::super) fn set_preview_mode(mode: PreviewMode) {
    commit_config(|config| {
        config.preview_mode = mode;
        config.preview_enabled = true;
        config.pin_enabled = true;
    });
    crate::shell::key_input::refresh();
    refresh_pin();
}

/// `Preview Mode → Toggle Key`: what one press flips under the mode — `Both` (both gates),
/// `HoverOnly` (hover gate), `PinOnly` (pin gate); outside `Both`,
/// `AppConfig::toggle_key_target_in_effect` forces the single standing gate.
///
/// CONTRACT: `commit_config` also runs `AppConfig::repair_stranded_pin_gate()`; when it repairs the
/// stranded `Both` + `HoverOnly` target + `pin_enabled == false` state (unreachable by key or tray
/// row), `pin_enabled` is restored and `key_input::refresh()` rebinds the pin key. Otherwise
/// write-only; nothing on screen is rebuilt.
pub(in super::super) fn set_toggle_key_target(target: ToggleKeyTarget) {
    let pin_gate_restored = commit_config(|config| {
        config.toggle_key_target = target;
        config.repair_stranded_pin_gate()
    });
    if pin_gate_restored {
        crate::shell::key_input::refresh();
    }
}

/// `Volume → Video` level: audio level for films (`video_volume`, one of `VOLUME_CHOICES`).
///
/// CONTRACT: an out-of-range index is a no-op; sends `PreviewMessage::TrayVolume { audio: false }`
/// (`src/ui/preview_window/pin_chrome_layout.rs::tray_volume_moved`) so a pin playing a film takes
/// the new level now and a hover's mixer is updated; otherwise read at player start
/// (`src/ui/preview_window/audio_engine.rs::current_video_volume`).
pub(in super::super) fn set_video_volume(index: u16) {
    let Some(volume) = VOLUME_CHOICES.get(index as usize).copied() else {
        return;
    };

    publish_config_change(
        |config| {
            config.video_volume = volume;
        },
        &[PreviewMessage::TrayVolume { audio: false }],
    );
}

/// `Volume → Audio` level: audio level for sounds (`audio_volume`, one of `VOLUME_CHOICES`).
///
/// CONTRACT: an out-of-range index is a no-op; sends `PreviewMessage::TrayVolume { audio: true }`
/// (`src/ui/preview_window/pin_chrome_layout.rs::tray_volume_moved`) so a pin playing a sound takes
/// the new level now; otherwise read at player start
/// (`src/ui/preview_window/audio_engine.rs::current_audio_volume`).
pub(in super::super) fn set_audio_volume(index: u16) {
    let Some(volume) = VOLUME_CHOICES.get(index as usize).copied() else {
        return;
    };

    publish_config_change(
        |config| {
            config.audio_volume = volume;
        },
        &[PreviewMessage::TrayVolume { audio: true }],
    );
}

/// `Preview Settings → Audio → Seek`: where a hovered sound starts (`audio_seek`; choices
/// `AUDIO_SEEK_CHOICES`, `AudioSeek::{Remember, Start, Middle, Random}`).
///
/// CONTRACT: an out-of-range index is a no-op. `commit_config` only: an already-playing sound is left
/// where it is; the next sound reads it at start (`audio_engine.rs::current_audio_seek`).
pub(in super::super) fn set_audio_seek(index: u16) {
    let Some(seek) = audio_seek_at(index) else {
        return;
    };

    commit_config(|config| {
        config.audio_seek = seek;
    });
}

/// `AudioSeek` at `index` in `AUDIO_SEEK_CHOICES`; out-of-range is `None` (shared by the hover and
/// pinned seek menus).
pub(in super::super) fn audio_seek_at(index: u16) -> Option<AudioSeek> {
    AUDIO_SEEK_CHOICES.get(index as usize).copied()
}

/// `Preview Settings → Audio → Pin Mode → Seek`: where a pinned sound starts
/// (`pin_mode_audio_seek`; same `AUDIO_SEEK_CHOICES` table as the hover's `Seek`).
///
/// CONTRACT: an out-of-range index is a no-op; `commit_config` only — an already-playing sound is
/// left where it is, and the next pinned sound reads it at start.
pub(in super::super) fn set_pin_mode_audio_seek(index: u16) {
    let Some(seek) = audio_seek_at(index) else {
        return;
    };

    commit_config(|config| {
        config.pin_mode_audio_seek = seek;
    });
}

/// `End of File` under `Preview Settings → Video → Pin Mode` and `Audio → Pin Mode`: what a pinned
/// film (`video = true`, `pin_mode_video_end_of_file`) or sound (`pin_mode_audio_end_of_file`) does at
/// end of pass — `Pause`, `Loop`, `Continue` (`PinEndOfFile`; `Continue` is the tray's `Jump`).
///
/// CONTRACT: an out-of-range index is a no-op; `commit_config` only. GOTCHA: FFmpeg's own looping
/// player (`ffplay -loop`) does not see a changed end until restarted (seek/resume/swap/take-up;
/// `audio_engine.rs::pin_audio_loops`). A media-engine sound's self-loop is read live at the pass
/// seam (`audio_engine.rs::pinned_native_audio_end` -> `native_audio_pass_end`), so moving off or
/// onto `Loop` reaches a sound the engine is already playing.
pub(in super::super) fn set_pin_end_of_file(index: u16, video: bool) {
    let Some(end_of_file) = end_of_file_at(index) else {
        return;
    };

    commit_config(|config| {
        if video {
            config.pin_mode_video_end_of_file = end_of_file;
        } else {
            config.pin_mode_audio_end_of_file = end_of_file;
        }
    });
}

/// `Video → Loop` / `Audio → Loop`: whether a hovered film (`video = true`, `video_loop`) or sound
/// (`audio_loop`) loops at end of file.
///
/// CONTRACT: `commit_config` only; read when a player is started
/// (`video_playback.rs::current_video_loop`, `audio_engine.rs::current_audio_loop`), so a playing file
/// is left as it is.
pub(in super::super) fn toggle_loop(video: bool) {
    commit_config(|config| {
        if video {
            config.video_loop = !config.video_loop;
        } else {
            config.audio_loop = !config.audio_loop;
        }
    });
}

/// Anchor kind a `Shuffle` row toggles (`Pin Mode → Shuffle` under Image/Video/Audio); one setting
/// per kind: `pin_mode_video_shuffle`, `pin_mode_audio_shuffle`, `pin_mode_image_shuffle`.
pub(in super::super) enum PinShuffle {
    Video,
    Audio,
    Image,
}

/// `Shuffle` row for one pinned anchor kind: flips its `pin_mode_*_shuffle` setting.
///
/// CONTRACT: nothing on screen is rebuilt. A step re-plans the walk under live config
/// (`pin_walk.rs::answer_pin_job` picks shuffle/pool from `config.pin_mode_*_shuffle`), so the next
/// step (Next/Previous, forward key, `End of File -> Jump`) uses the new order. A step back is the
/// previous file of the order in hand, shuffle or not (`PinStep::step`).
pub(in super::super) fn toggle_pin_shuffle(kind: PinShuffle) {
    commit_config(|config| match kind {
        PinShuffle::Video => config.pin_mode_video_shuffle = !config.pin_mode_video_shuffle,
        PinShuffle::Audio => config.pin_mode_audio_shuffle = !config.pin_mode_audio_shuffle,
        PinShuffle::Image => config.pin_mode_image_shuffle = !config.pin_mode_image_shuffle,
    });
}

/// `Audio → Pin Mode → Playlist → Camera Follows on Seek`: whether a pinned sound's playlist band
/// scrolls its camera to the row the walk stepped onto (`pin_mode_audio_camera_follows`).
///
/// CONTRACT: `commit_config` only; read when a step lands
/// (`pin_playlist.rs::the_camera_follows_a_seek`), so the band already up keeps its scroll and the
/// next step follows.
pub(in super::super) fn toggle_pin_camera_follows() {
    commit_config(|config| {
        config.pin_mode_audio_camera_follows = !config.pin_mode_audio_camera_follows;
    });
}

/// `Audio → Pin Mode → Playlist → Always Open Playlist`: whether a sound taken up pinned comes up
/// with its playlist band open (`pin_mode_audio_playlist_always_open`).
///
/// CONTRACT: `commit_config` only; read at the next pin take-up
/// (`pin_playlist.rs::open_for_the_card`, the one road that opens a band with no press behind it); a
/// band already carried is left as the hand left it.
pub(in super::super) fn toggle_pin_playlist_always_open() {
    commit_config(|config| {
        config.pin_mode_audio_playlist_always_open = !config.pin_mode_audio_playlist_always_open;
    });
}

/// `Placement → Position`: `true` = `Follow Cursor`, `false` = `Best Position` (`follow_cursor`;
/// default `false`).
///
/// CONTRACT: `commit_config` only; read live when a custom preview is placed
/// (`custom_preview.rs::follow_cursor`); nothing on screen is rebuilt.
pub(in super::super) fn set_follow_cursor(follow: bool) {
    commit_config(|config| {
        config.follow_cursor = follow;
    });
}

/// `Scaling → Bypass Placement`: flips `bypass_placement` — a custom preview skips Position and
/// `Avoid`, is sized against the whole work area, and on mouse hovers is placed in the largest
/// cursor-free half-plane (keyboard hovers centre it)
/// (`src/ui/preview_window/layout.rs::{compute_mouse_layout, compute_keyboard_layout}`).
///
/// CONTRACT: `commit_config` only; read live at custom preview placement
/// (`src/ui/preview_window/custom_preview.rs::bypass_placement`).
pub(in super::super) fn toggle_bypass_placement() {
    commit_config(|config| {
        config.bypass_placement = !config.bypass_placement;
    });
}

/// `Custom Preview → Enable`: master switch for custom preview presets (`custom_preview_enabled`;
/// presets stay saved when off, `src/config/config/custom_presets.rs::preset_for`).
///
/// CONTRACT: writes the flipped flag and sends `PreviewMessage::Refresh`; on disable the Refresh arm
/// hides a showing custom preview and republishes the hover
/// (`src/ui/preview_window/event_loop.rs`), and `commit_config` wakes the hook (`wake_tray`) so
/// routing drops presets.
pub(in super::super) fn toggle_custom_preview_enabled() {
    publish_config_change(
        |config| {
            config.custom_preview_enabled = !config.custom_preview_enabled;
        },
        &[PreviewMessage::Refresh],
    );
}

/// `AvoidMode` at `index` in `AVOID_CHOICES`; out-of-range is `None`.
pub(in super::super) fn avoid_mode_at(index: u16) -> Option<AvoidMode> {
    AVOID_CHOICES.get(index as usize).copied()
}

/// `Placement → Avoid` submenu: how far a preview is kept off the hovered/focused item (`avoid_mode`;
/// `AvoidMode::Off`, `Filename`, `FilenameColumn`, `Details`).
///
/// CONTRACT: an out-of-range index is a no-op; `commit_config` only. The avoid region is measured
/// with the hover (`src/shell/explorer_hook/locations.rs::avoid_mode`), so it applies to the next
/// hover rather than moving the preview already up.
pub(in super::super) fn set_avoid_mode(index: u16) {
    let Some(mode) = avoid_mode_at(index) else {
        return;
    };

    commit_config(|config| {
        config.avoid_mode = mode;
    });
}

/// Tick in ms at `index` in `TICK_CHOICES_MS`; out-of-range is `None`.
fn tick_ms_at(index: u16) -> Option<u64> {
    TICK_CHOICES_MS.get(index as usize).copied()
}

/// `Explorer Poll`: how often the Explorer hook looks at the pointer while Explorer has focus
/// (`tick_ms`, `src/shell/explorer_hook/window_state.rs::explorer_pace`; `DEFAULT_TICK_MS` = 15).
/// UNIT: milliseconds, sanitized by `sanitize_tick_ms` to `8..=1000`. Other explorer states use
/// fixed sleeps. `commit_config` only: a slower tick delays noticing the pointer left (preview stays
/// longer) and a faster one answers sooner at more Explorer crossings.
pub(in super::super) fn set_tick_ms(index: u16) {
    let Some(tick_ms) = tick_ms_at(index) else {
        return;
    };

    commit_config(|config| {
        config.tick_ms = sanitize_tick_ms(tick_ms);
    });
}

/// `Scaling → Image` (`preview_scale`): share a picture is drawn at (`BITMAP_SCALE_CHOICES`:
/// `FitToScreen`, reduced fit shares, own-size percents).
///
/// CONTRACT: an out-of-range index is a no-op; `commit_config` only. The share is part of the
/// placement a preview is opened with (`preview_scale.rs::HoverScales`), so it applies to the next
/// hover; a `ConfigChanged` scale diff invalidates cached hover facts for pin take-ups.
pub(in super::super) fn set_preview_scale(index: u16) {
    let Some(scale) = bitmap_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.preview_scale = scale;
    });
}

/// `Scaling → Video` (`video_scale`): share a video is drawn at, using the same
/// `BITMAP_SCALE_CHOICES` table as pictures — `FitToScreen`/reduced shares = room given to the
/// player's window, `Percent` = share of the film's own pixels. `commit_config` only; next hover.
pub(in super::super) fn set_video_scale(index: u16) {
    let Some(scale) = bitmap_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.video_scale = scale;
    });
}

/// `Scaling → Animated` (`animated_scale`): share an animated picture is drawn at (same
/// `BITMAP_SCALE_CHOICES` table). Only multi-frame GIF/WebP/PNG (or an unreadable sequence format) use
/// it; a still one keeps `preview_scale` (`preview_scale.rs::effective_preview_scale_of`).
/// `commit_config` only; next hover.
pub(in super::super) fn set_animated_scale(index: u16) {
    let Some(scale) = bitmap_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.animated_scale = scale;
    });
}

/// `Scaling → Ebook` (`ebook_scale`): share of display room a PDF/comic page is drawn at
/// (`DOCUMENT_SCALE_CHOICES`, applied via `fit_reduced`; `Percent` = share of room).
///
/// CONTRACT: an out-of-range index is a no-op; `commit_config` only; next hover (placement share,
/// `preview_scale.rs::HoverScales`).
pub(in super::super) fn set_ebook_scale(index: u16) {
    let Some(scale) = document_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.ebook_scale = scale;
    });
}

/// `Scaling → Document` (`document_scale`): share of display room for the `Document` kind — both the
/// page exported by Office and the page a render engine drew (`Document | Libre` in
/// `preview_scale.rs::scale_of_kind`). `commit_config` only; next hover.
pub(in super::super) fn set_document_scale(index: u16) {
    let Some(scale) = document_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.document_scale = scale;
    });
}

/// `Scaling → Audio` (`audio_scale`, `AUDIO_SCALE_CHOICES`): share of display room a sound's card is
/// laid out over (the card is laid out in the room, not scaled from a bitmap). `commit_config` only;
/// next hover.
pub(in super::super) fn set_audio_scale(index: u16) {
    let Some(scale) = audio_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.audio_scale = scale;
    });
}

/// `Scaling → Font` (`font_scale`): share of display room a font specimen page is drawn at
/// (`preview_scale.rs::scale_of_kind`). `commit_config` only; next hover.
pub(in super::super) fn set_font_scale(index: u16) {
    let Some(scale) = document_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.font_scale = scale;
    });
}

/// `Scaling → Design` (`design_scale`): share of display room the picture a design document keeps is
/// drawn at (a document-rule share, not a picture-own-size share). `commit_config` only; next hover.
pub(in super::super) fn set_design_scale(index: u16) {
    let Some(scale) = document_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.design_scale = scale;
    });
}

/// `Scaling → Vector` (`vector_scale`): share of display room a vector drawing is replayed over
/// (replayed at any size; `preview_scale.rs::scale_of_kind`). `commit_config` only; next hover.
pub(in super::super) fn set_vector_scale(index: u16) {
    let Some(scale) = document_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.vector_scale = scale;
    });
}

/// `Scaling → 3D` (`model_scale`): share of display room an f3d-rendered model is drawn at (a scene
/// has no own size; `src/formats/f3d_render.rs` draws at the requested box). `commit_config` only;
/// next hover.
pub(in super::super) fn set_model_scale(index: u16) {
    let Some(scale) = document_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.model_scale = scale;
    });
}

/// `Scaling → Text` (`text_scale`): ceiling on the work-area room a text page is measured in, not a
/// zoom (`preview_scale.rs`, `dimensions.rs::text_box_room`). `commit_config` only; next hover.
pub(in super::super) fn set_text_scale(index: u16) {
    let Some(scale) = document_scale_at(index) else {
        return;
    };

    commit_config(|config| {
        config.text_scale = scale;
    });
}

/// `PreviewScale` at `index` in `BITMAP_SCALE_CHOICES` (shared by `Scaling → Image/Video/Animated`):
/// fit shares of display room (`FitToScreen`, `FitToScreenReduced`) or own-size percents
/// (`Percent`); out-of-range is `None`.
pub(in super::super) fn bitmap_scale_at(index: u16) -> Option<PreviewScale> {
    BITMAP_SCALE_CHOICES.get(index as usize).copied()
}

/// Delay in ms at `index` in `TIMING_DELAY_CHOICES_MS` (shared by `Timing → Hover Delay`,
/// `Rehover Delay` and `Settling Delay`); out-of-range is `None`.
pub(in super::super) fn timing_delay_at(index: u16) -> Option<u64> {
    TIMING_DELAY_CHOICES_MS.get(index as usize).copied()
}

/// `Timing → Hover Delay` (`hover_delay_ms`): pointer rest time before a preview opens.
/// `commit_config` only; read by the hook's `HookConfigSnapshot` on its next tick.
pub(in super::super) fn set_hover_delay(index: u16) {
    let Some(delay_ms) = timing_delay_at(index) else {
        return;
    };

    commit_config(|config| {
        config.hover_delay_ms = delay_ms;
    });
}

/// `Timing → Rehover Delay` (`same_file_rehover_delay_ms`): wait before the same file is shown again.
/// `commit_config` only; read by the hook's `HookConfigSnapshot` on its next tick.
pub(in super::super) fn set_same_file_rehover_delay(index: u16) {
    let Some(delay_ms) = timing_delay_at(index) else {
        return;
    };

    commit_config(|config| {
        config.same_file_rehover_delay_ms = delay_ms;
    });
}

/// `Timing → Settling Delay` (`settling_delay_ms`): pointer stillness required before any preview
/// opens. `commit_config` only; read by the hook's `HookConfigSnapshot` on its next tick.
pub(in super::super) fn set_settling_delay(index: u16) {
    let Some(delay_ms) = timing_delay_at(index) else {
        return;
    };

    commit_config(|config| {
        config.settling_delay_ms = delay_ms;
    });
}

/// Open a URL (the `Components` rows' download pages via
/// `src/shell/tray/submenus.rs::open_codec_page`) with the Shell's `open` verb through
/// `app::hand_off::open` — the same road `updates::open_release_page` uses; nothing is fetched or
/// run here.
pub(in super::super) fn open_link(url: &str) {
    // Elevated run: `hand_off::open` starts the browser through the desktop Shell token, so the
    // page opens in the user's own browser rather than an administrator's (see
    // `src/app/hand_off.rs`).
    crate::app::hand_off::open(url, None);
}

/// `Open Config File`: flush `CONFIG` to `config.ini` (`save()` is a no-op while
/// `settings_io.rs::file_is_ahead_of_us`), then hand `paths::plain_path` of the path to the Shell
/// (`app::hand_off::open`) so an `.ini` editor opens.
pub(in super::super) fn open_config_file() {
    if let Ok(config) = CONFIG.lock() {
        config.save();
    }

    if let Some(path) = crate::config::config::AppConfig::config_path() {
        // `plain_path` strips the `\\?\` verbatim prefix the Shell rejects; on an elevated run
        // `hand_off::open` hands off through the desktop token so the user's own editor opens
        // (see `src/app/hand_off.rs`).
        crate::app::hand_off::open(&crate::paths::plain_path(&path), None);
    }
}

/// `Engine → Office Engine → Fallback`: which engine is asked when the chosen Office engine cannot
/// read a document (`office_fallback`; `Best` walks installed engines, `ArtCraft` expands to the
/// family member; `src/formats/office_formats.rs::for_document`).
///
/// CONTRACT: latched at preview build together with `office_engine`
/// (`src/config/config/engines_in_effect.rs`); nothing on screen is rebuilt and an already-up
/// document keeps its page.
pub(in super::super) fn set_office_fallback(fallback: crate::config::config::OfficeFallback) {
    commit_config(|config| {
        config.office_fallback = fallback;
    });
}
