//! Config value shapes and their `config.ini` spellings (`as_str` + `from_str`/`resolve`), so
//! `src/config/config/ini_mapping.rs` reads and writes settings without knowing the file's
//! shape. `PreviewType` is the exception: a gate enum mapped onto `AppConfig` bools, with no
//! ini word of its own.

use std::collections::HashSet;
use std::sync::Mutex;
use std::time::Duration;

use once_cell::sync::Lazy;

use crate::config::theme_files;
use crate::formats::codecs;

use super::app_config::AppConfig;
use super::defaults::{
    sanitize_audio_scale_percent, sanitize_preview_scale_percent, DEFAULT_ANIMATED_SCALE_PERCENT,
    DEFAULT_AUDIO_SCALE_PERCENT, DEFAULT_FONT_SCALE_PERCENT, DEFAULT_PREVIEW_SCALE_PERCENT,
    DEFAULT_VIDEO_SCALE_PERCENT, MAX_AFK_TIMER_SECS, MAX_BEAT_HZ, MAX_OFFICE_ENGINE_IDLE_SECS,
    MIN_BEAT_HZ,
};

/// How a preview is sized: a display-room fit or a percentage.
/// UNIT: percent; `sanitize_preview_scale_percent` maps `0` -> `100` and clamps `1..=1000`.
/// GOTCHA: the basis depends on the kind and its call site, not the variant.
/// `src/ui/preview_window/preview_scale.rs::scale_of_kind` applies `Percent(n)` raw as own pixels
/// for pictures/video/animated (`scales.picture`/`scales.video`) and routes only the `Document`
/// workbook-raster fallback through `bitmap_at_display_scale`; pages, drawings, documents, fonts
/// and models go through `fit_reduced` (display room). Sound cards take `audio_scale` as a
/// work-area share in `src/ui/preview_window/dimensions.rs::audio_box_room`; `text_scale` is the
/// work-area measure ceiling.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PreviewScale {
    /// Fit the available display room.
    FitToScreen,
    /// Display-room fit reduced to `percent` of that room.
    /// CONTRACT: `as_str` writes `screen N`; `fit_reduced` produces it from `Percent(<100)` for
    /// display-room kinds; bitmap scales store it as their `By Screen` menu choices.
    FitToScreenReduced(u32),
    /// `percent` of the preview's basis — own pixels for bitmaps, display room for the
    /// page/drawing/document/font/audio/model kinds and work-area room for text (see enum `GOTCHA`).
    Percent(u32),
}

impl PreviewScale {
    pub fn as_str(self) -> String {
        match self {
            Self::FitToScreen => "fit".to_string(),
            // GOTCHA: writes the held `percent` unsanitized as `screen N`; `from_str`
            // re-sanitizes through `sanitize_preview_scale_percent` (clamp `1..=1000`).
            Self::FitToScreenReduced(percent) => format!("screen {percent}"),
            Self::Percent(percent) => sanitize_preview_scale_percent(percent).to_string(),
        }
    }

    /// Requested scale factor, or `None` for the two fit variants.
    /// CONTRACT: `Percent(n)` -> `Some(sanitize_preview_scale_percent(n) as f32 / 100.0)`
    /// (UNIT: ratio, `0.01..=10.0`); `FitToScreen`/`FitToScreenReduced` -> `None` (layout uses
    /// the fit; `fit_share` carries a reduced share). Callers: `scale_in_room`
    /// (`src/ui/preview_window/pixels.rs`), `text_box_room` / `audio_font_scale_percent` /
    /// `audio_box_room` (`src/ui/preview_window/dimensions.rs`).
    pub fn target_scale(self) -> Option<f32> {
        match self {
            Self::FitToScreen | Self::FitToScreenReduced(_) => None,
            Self::Percent(percent) => Some(sanitize_preview_scale_percent(percent) as f32 / 100.0),
        }
    }

    /// Fit multiplier applied after the fit scale (`src/ui/preview_window/pixels.rs::scale_in_room`).
    /// CONTRACT: `FitToScreenReduced(n)` -> `sanitize_preview_scale_percent(n) as f32 / 100.0`
    /// (UNIT: ratio `0.01..=10.0`; `< 1.0` for menu shares `10..=75`, may exceed `1.0` for a
    /// hand-edited `screen >100`); every other variant -> `1.0`.
    pub fn fit_share(self) -> f32 {
        match self {
            Self::FitToScreenReduced(percent) => {
                sanitize_preview_scale_percent(percent) as f32 / 100.0
            }
            _ => 1.0,
        }
    }

    /// Reads a `config.ini` scale value; `None` for an unrecognised value (caller keeps held).
    /// CONTRACT: case/space-insensitive, trailing `%` stripped; fit words (`fit`,
    /// `fit to screen` and `-`/`_`/no-space variants) -> `FitToScreen`; `screen N` /
    /// `N of screen` -> `FitToScreenReduced(sanitize(N))`; `N` -> `Percent(sanitize(N))` through
    /// `sanitize_preview_scale_percent` (`0` -> `100`, clamp `1..=1000`).
    pub(crate) fn from_str(value: &str) -> Option<Self> {
        Self::from_str_with(value, sanitize_preview_scale_percent)
    }

    /// Audio-card scale reader: same word/number cascade as `from_str`, through
    /// `sanitize_audio_scale_percent` instead of the picture bounds.
    /// CONTRACT: `0` -> `10` (`DEFAULT_AUDIO_SCALE_PERCENT`), else clamp `1..=100` (a
    /// hand-edited value past the whole display is the whole display); `None` leaves the held
    /// `audio_scale`. UNIT: percent of display room
    /// (`src/ui/preview_window/dimensions.rs::audio_box_room`).
    pub(crate) fn from_audio_str(value: &str) -> Option<Self> {
        Self::from_str_with(value, sanitize_audio_scale_percent)
    }

    /// Shared `config.ini` cascade for `from_str` and `from_audio_str`.
    /// ORDER: trim + lowercase -> strip trailing `%` and trim -> fit words; else
    /// `reduced_fit_from_str`; else `parse::<u32>()` -> `Percent(sanitize(n))`. `sanitize` is
    /// the only difference between picture and audio bounds.
    fn from_str_with(value: &str, sanitize: fn(u32) -> u32) -> Option<Self> {
        let normalized = value.trim().to_ascii_lowercase();
        let normalized = normalized.trim_end_matches('%').trim();

        match normalized {
            "fit" | "fit to screen" | "fit-to-screen" | "fit_to_screen" | "fittoscreen" => {
                Some(Self::FitToScreen)
            }
            _ => Self::reduced_fit_from_str(normalized, sanitize).or_else(|| {
                normalized
                    .parse::<u32>()
                    .ok()
                    .map(|percent| Self::Percent(sanitize(percent)))
            }),
        }
    }

    /// Reads `screen N` (spaces/`-` after `screen` trimmed, `screen10` accepted) or
    /// `N of screen` into `FitToScreenReduced(sanitize(N))`; `None` otherwise.
    /// UNIT: percent of display room; `sanitize` is the caller setting's clamp.
    fn reduced_fit_from_str(normalized: &str, sanitize: fn(u32) -> u32) -> Option<Self> {
        let percent = normalized
            .strip_prefix("screen")
            .map(|rest| rest.trim_matches([' ', '-']))
            .or_else(|| normalized.strip_suffix("of screen").map(|rest| rest.trim()))?;

        percent
            .parse::<u32>()
            .ok()
            .map(|percent| Self::FitToScreenReduced(sanitize(percent)))
    }
}

/// PDF (`Ebook`) page scale default: `FitToScreen` = the whole display room, applied by
/// `src/ui/preview_window/preview_scale.rs::fit_reduced`. UNIT: percent of display room (not
/// of the page); percentages `>= 100` behave as `FitToScreen`.
pub const DEFAULT_EBOOK_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// `Document` page scale default: `FitToScreen` = the whole display room; one setting for
/// both Document halves (app-exported page and render-engine page), applied by
/// `src/ui/preview_window/preview_scale.rs::fit_reduced`.
pub const DEFAULT_DOCUMENT_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// Picture scale default: `Percent(100)` = the file's own pixel size.
/// CONTRACT: covers pictures (`Images`, `Magick`) and any kind without a dedicated scale;
/// `video_scale` and `animated_scale` have separate defaults not seeded from `preview_scale`.
pub const DEFAULT_PREVIEW_SCALE: PreviewScale =
    PreviewScale::Percent(DEFAULT_PREVIEW_SCALE_PERCENT);
/// Video scale default: `Percent(100)` = the film's own pixel size.
/// CONTRACT: independent of `preview_scale` (missing `video_scale` keeps this default); a
/// `By Screen` menu share is stored as `FitToScreenReduced`, a `By Own Size` share as `Percent`.
pub const DEFAULT_VIDEO_SCALE: PreviewScale = PreviewScale::Percent(DEFAULT_VIDEO_SCALE_PERCENT);
/// Animated-picture scale default: `Percent(100)` = the file's own pixel size.
/// GOTCHA: while `animated_scale == preview_scale` the animation probe is skipped
/// (`src/ui/preview_window/preview_scale.rs::animated_scale_for`); missing key is not seeded
/// from `preview_scale`.
pub const DEFAULT_ANIMATED_SCALE: PreviewScale =
    PreviewScale::Percent(DEFAULT_ANIMATED_SCALE_PERCENT);
/// Sound-card scale default: `Percent(10)` = a tenth of the display room (the measured card
/// anchor). UNIT: percent of display room, `sanitize_audio_scale_percent` (`0` -> `10`, clamp
/// `1..=100`); menu offers 25/20/15/10/7/5 (`src/shell/tray/ids.rs::AUDIO_SCALE_CHOICES`).
/// A card holds no file bitmap: room width is the share of the work area plus margins, font
/// scale derives from the share, card height is content-driven
/// (`src/ui/preview_window/dimensions.rs::audio_box_room`, `audio_font_scale_percent`).
pub const DEFAULT_AUDIO_SCALE: PreviewScale = PreviewScale::Percent(DEFAULT_AUDIO_SCALE_PERCENT);
/// Vector-drawing scale default: `FitToScreen` = the whole display room. Both halves redraw at
/// whatever box they are asked for (SVG in WebView2, metafiles/EPS replayed by GDI), so the
/// room is free quality; a percentage below 100 reduces the room rather than being ignored
/// (`src/ui/preview_window/preview_scale.rs::fit_reduced`).
pub const DEFAULT_VECTOR_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// Design-document scale default: `FitToScreen` = the whole display room, applied by
/// `src/ui/preview_window/preview_scale.rs::fit_reduced`. The preview is the format's
/// merged/flattened picture, or an engine-drawn page where one exists
/// (`src/ui/preview_window/load.rs::load_design_preview`).
pub const DEFAULT_DESIGN_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// 3D-model scale default: `FitToScreen` = the whole display room. A scene has no own size:
/// the share scales the nominal 1280x800 box (`src/formats/f3d_render.rs::model_box`), applied
/// by `src/ui/preview_window/preview_scale.rs::fit_reduced`.
pub const DEFAULT_MODEL_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// Font-specimen scale default: `Percent(50)` = half the display room; applied by
/// `src/ui/preview_window/preview_scale.rs::fit_reduced`. UNIT: share of display room the
/// nominal 1500x1000 specimen box
/// (`src/readers/font_preview/specimen.rs::SPECIMEN_WIDTH`) is narrowed to; WHY 50%: a
/// specimen is a page of text rather than a document, and half the display holds the pangram
/// legibly at a glance.
pub const DEFAULT_FONT_SCALE: PreviewScale = PreviewScale::Percent(DEFAULT_FONT_SCALE_PERCENT);
/// Text-page scale default: `FitToScreen` = the whole work area as the measure ceiling.
/// CONTRACT: `text_scale` is a ceiling on the room in which text is measured, not a zoom;
/// `Percent(n)` uses `min(n / 100, 1.0)` of the work area and a page that takes less keeps
/// its own box (`src/ui/preview_window/dimensions.rs::text_box_room`).
pub const DEFAULT_TEXT_SCALE: PreviewScale = PreviewScale::FitToScreen;

/// Which engine an Office document's page is asked of, as the tray's `Engine → Office Engine`
/// lists it.
/// CONTRACT: four tray choices map to this enum — `MicrosoftOffice`, `LibreOffice`,
/// `OnlyOffice`, and `ArtCraft`; the trio members (`WordCraft`, `GridCraft`, `DeckCraft`) are
/// real engines in their own right and `ArtCraft` is only a choice, expanded per document family
/// (`wordcraft-cli.exe`, `gridcraft-cli.exe`, `deckcraft-cli.exe`) and never a cache key.
/// XREF: `src/formats/office_formats.rs::page_engine`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeEngine {
    /// Word, Excel or PowerPoint through the installed app.
    /// CONTRACT: `reads` claims the Word/Excel/PowerPoint families (`app_for`), and
    /// `available_for` requires the owning app installed (`app_installed`); otherwise the
    /// fallback chain answers (default `Best`: LibreOffice next).
    MicrosoftOffice,
    /// The render engine for every Office document, where installed (`reads` is always true).
    LibreOffice,
    /// ONLYOFFICE's Document Builder (`docbuilder.exe`); reads ONLYOFFICE's supported formats.
    /// XREF: `src/engines/cli_office_render.rs`.
    OnlyOffice,
    /// WordCraft CLI (`wordcraft-cli.exe`), Word family only (`reads` = `OfficeApp::Word`).
    /// XREF: `src/engines/cli_office_render.rs`.
    WordCraft,
    /// GridCraft CLI (`gridcraft-cli.exe`), Excel family only (`reads` = `OfficeApp::Excel`).
    /// XREF: `src/engines/cli_office_render.rs`.
    GridCraft,
    /// DeckCraft CLI (`deckcraft-cli.exe`), PowerPoint family only
    /// (`reads` = `OfficeApp::PowerPoint`). XREF: `src/engines/cli_office_render.rs`.
    DeckCraft,
    /// The ArtCraft trio as one choice: the member for the document's family is asked instead
    /// (`src/formats/office_formats.rs::for_document`); never an engine a page is keyed by.
    ArtCraft,
}

impl OfficeEngine {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::MicrosoftOffice => "microsoft_office",
            Self::LibreOffice => "libreoffice",
            Self::OnlyOffice => "onlyoffice",
            Self::WordCraft => "wordcraft",
            Self::GridCraft => "gridcraft",
            Self::DeckCraft => "deckcraft",
            Self::ArtCraft => "artcraft",
        }
    }

    /// The name the tray lists this engine under.
    pub fn label(self) -> &'static str {
        match self {
            Self::MicrosoftOffice => "Microsoft Office",
            Self::LibreOffice => "LibreOffice",
            Self::OnlyOffice => "ONLYOFFICE",
            Self::WordCraft => "WordCraft",
            Self::GridCraft => "GridCraft",
            Self::DeckCraft => "DeckCraft",
            Self::ArtCraft => "ArtCraft",
        }
    }

    /// Whether this engine runs through `src/engines/cli_office_render.rs` (ONLYOFFICE and the
    /// three ArtCraft CLIs) rather than an application interface (`MicrosoftOffice`,
    /// `LibreOffice`). The CLI engines share one pipeline; only program name and arguments differ.
    pub fn is_cli(self) -> bool {
        matches!(
            self,
            Self::OnlyOffice | Self::WordCraft | Self::GridCraft | Self::DeckCraft
        )
    }

    /// Whether a hover of this engine's is a ranged first page — first slide, sheet or page —
    /// with the whole document converted apart for a pin under the `-full` artifact name
    /// (`src/engines/document_cache.rs::whole_engine`).
    /// CONTRACT: true for `LibreOffice`, `WordCraft`, `GridCraft`, `DeckCraft`; false for
    /// `OnlyOffice` (no page selection, so its one conversion is both hover and whole),
    /// `MicrosoftOffice` (exports a hover page, and a pin-demand whole doc under the same
    /// `-full` key for all families; see `src/engines/office_render.rs`), and `ArtCraft` (a
    /// choice, never asked directly).
    pub(crate) fn ranges_hover(self) -> bool {
        matches!(
            self,
            Self::LibreOffice | Self::WordCraft | Self::GridCraft | Self::DeckCraft
        )
    }

    /// The engine a `config.ini` value names, or `None` for an unrecognised value: the held
    /// setting stays and `differs` rewrites the file with the value actually in use
    /// (`src/config/config/ini_mapping.rs::differs`).
    /// GOTCHA: `wordcraft` parses as `WordCraft` here; `reset_unavailable_choices`
    /// (`src/formats/office_formats.rs`) migrates a stored `WordCraft` choice to `ArtCraft` at
    /// load/reload.
    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "microsoft_office" | "microsoft office" | "msoffice" | "office" => {
                Some(Self::MicrosoftOffice)
            }
            "libreoffice" | "libre" | "soffice" => Some(Self::LibreOffice),
            "onlyoffice" | "only office" => Some(Self::OnlyOffice),
            "wordcraft" | "word craft" => Some(Self::WordCraft),
            "gridcraft" | "grid craft" => Some(Self::GridCraft),
            "deckcraft" | "deck craft" => Some(Self::DeckCraft),
            "artcraft" | "art craft" => Some(Self::ArtCraft),
            _ => None,
        }
    }
}

/// Fallback asked when the chosen Office engine cannot read a document, as the tray's
/// `Engine → Office Engine → Fallback` lists it.
/// CONTRACT: `Best` = chain of Microsoft Office, LibreOffice, ONLYOFFICE, WordCraft, GridCraft,
/// DeckCraft (chosen engine first, deduped); a named variant adds only its engine, with
/// `ArtCraft` expanded per document family. A candidate is skipped when it does not read the
/// document or is not installed; if the whole chain is unavailable,
/// `src/formats/office_formats.rs::for_document` returns Microsoft Office when the family's app
/// is installed, else LibreOffice. GOTCHA: fallback only covers an engine that cannot read the
/// format, not one that reads it and then fails to render.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeFallback {
    /// Walk all engines in app order: Microsoft Office, LibreOffice, ONLYOFFICE, WordCraft,
    /// GridCraft, DeckCraft.
    Best,
    MicrosoftOffice,
    LibreOffice,
    OnlyOffice,
    /// ArtCraft trio as one fallback choice: expanded to the family member
    /// (`src/formats/office_formats.rs::for_document`), so workbooks fall back to GridCraft and
    /// decks to DeckCraft — not WordCraft alone as the legacy value did.
    ArtCraft,
}

impl OfficeFallback {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Best => "best",
            Self::MicrosoftOffice => "microsoft_office",
            Self::LibreOffice => "libreoffice",
            Self::OnlyOffice => "onlyoffice",
            Self::ArtCraft => "artcraft",
        }
    }

    /// The name the tray lists this fallback under.
    pub fn label(self) -> &'static str {
        match self {
            Self::Best => "Best",
            Self::MicrosoftOffice => "Microsoft Office",
            Self::LibreOffice => "LibreOffice",
            Self::OnlyOffice => "ONLYOFFICE",
            Self::ArtCraft => "ArtCraft",
        }
    }

    /// The one engine this names, or `None` for `Best`, which is a walk of them all.
    pub fn engine(self) -> Option<OfficeEngine> {
        match self {
            Self::Best => None,
            Self::MicrosoftOffice => Some(OfficeEngine::MicrosoftOffice),
            Self::LibreOffice => Some(OfficeEngine::LibreOffice),
            Self::OnlyOffice => Some(OfficeEngine::OnlyOffice),
            Self::ArtCraft => Some(OfficeEngine::ArtCraft),
        }
    }

    /// The fallback a `config.ini` value names, or `None` for one that is neither.
    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "best" | "auto" => Some(Self::Best),
            "microsoft_office" | "microsoft office" | "msoffice" | "office" => {
                Some(Self::MicrosoftOffice)
            }
            "libreoffice" | "libre" | "soffice" => Some(Self::LibreOffice),
            "onlyoffice" | "only office" => Some(Self::OnlyOffice),
            // GOTCHA: legacy WordCraft-only fallback and the other member names all map to
            // `ArtCraft`; expansion per family happens in `for_document` (the old
            // WordCraft-only fallback left workbooks and decks with no engine).
            "artcraft" | "art craft" | "wordcraft" | "word craft" | "gridcraft" | "grid craft"
            | "deckcraft" | "deck craft" => Some(Self::ArtCraft),
            _ => None,
        }
    }
}

/// Which engine plays a video, as the tray's `Engine → Video Engine` lists it.
/// CONTRACT: `Best` (default) = mpv if installed, else the `Hybrid` size rule (FFmpeg for a
/// film `> VIDEO_FFMPEG_ABOVE_PIXELS` or unmeasured, Native otherwise). The other four name
/// one engine or rule: mpv (own window), the Windows media engine (this window's frame),
/// FFmpeg's `ffplay` (own window), or `Hybrid` (size rule regardless of mpv).
/// XREF: `src/ui/preview_window/video_hw.rs::resolve_video_engine`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum VideoEngine {
    /// The best engine this machine has for the file (mpv, else the `Hybrid` rule).
    Best,
    /// mpv in a window of its own; preferred over both other engines in `Best` wherever
    /// installed.
    Mpv,
    /// The media engine Windows has, drawn into this window's own frame.
    Native,
    /// FFmpeg's `ffplay` in a window of its own.
    Ffmpeg,
    /// Size rule between Native and FFmpeg (mpv never involved, even if installed): Native for
    /// a film at or below `VIDEO_FFMPEG_ABOVE_PIXELS` total pixels, FFmpeg for a larger or
    /// unmeasured film (a film the probe could not weigh is handed over).
    /// WHY: drawing a big film in this window costs more than handing it to a player.
    /// XREF: `src/ui/preview_window/video_hw.rs::resolve_video_engine`.
    Hybrid,
}

impl VideoEngine {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Best => "best",
            Self::Mpv => "mpv",
            Self::Native => "native",
            Self::Ffmpeg => "ffmpeg",
            Self::Hybrid => "hybrid",
        }
    }

    /// Whether this machine has the engine this choice names, read through the live config
    /// lock. `Best` and `Native` are always available; `Ffmpeg`/`Hybrid` need `ffplay`, `Mpv`
    /// needs `mpv`. Callers holding `&AppConfig` must use `installed_in` (see below).
    pub(crate) fn installed(self) -> bool {
        match self {
            Self::Best | Self::Native => true,
            Self::Ffmpeg | Self::Hybrid => codecs::ffplay_available(),
            Self::Mpv => codecs::mpv_available(),
        }
    }

    /// Whether this machine has the engine this choice names under `config`: picked
    /// `mpv.exe`/FFmpeg folder if it holds the player, detected installs otherwise.
    /// WHY not [`installed`]: callers holding the config (tray row grey-out, and
    /// `reset_engine_choices` at start/reload) would deadlock re-locking `CONFIG` on the same
    /// thread. XREF: `src/formats/office_formats.rs::OfficeEngine::installed_in`.
    /// INVARIANT: never locks `CONFIG`.
    pub(crate) fn installed_in(self, config: &AppConfig) -> bool {
        match self {
            Self::Best | Self::Native => true,
            Self::Ffmpeg | Self::Hybrid => codecs::ffplay_available_in(config),
            Self::Mpv => codecs::mpv_available_in(config),
        }
    }

    /// The engine a `config.ini` value names, or `None` for an unrecognised value (held setting
    /// stays; see `OfficeEngine::from_str`).
    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "best" | "auto" | "default" => Some(Self::Best),
            "mpv" => Some(Self::Mpv),
            "native" | "media_engine" | "media engine" | "media" | "windows" => Some(Self::Native),
            "ffmpeg" | "ffplay" | "ff" => Some(Self::Ffmpeg),
            "hybrid" | "native_ffmpeg" | "native_above" | "native then ffmpeg" => {
                Some(Self::Hybrid)
            }
            _ => None,
        }
    }
}

/// How long a kept-warm engine is held after its last document.
/// CONTRACT: one shape for five settings — `office_engine_idle` (Microsoft Office +
/// LibreOffice), `webview_idle` (WebView2: SVG, fonts, HTML), `webview_pdf_idle` (pinned
/// Full-Mode PDF browser env), `video_engine_idle` (resident mpv), `f3d_idle` (warm f3d
/// viewer). INI words: `away`/`until_away`/`until away`/`afk`;
/// `indefinite`/`indefinitely`/`forever`/`always`; or seconds (clamped
/// `<= MAX_OFFICE_ENGINE_IDLE_SECS`, 86400).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum EngineIdle {
    /// Kept while the user is active; let go when the run has gone `afk_timer_seconds` without
    /// hover/preview/pin activity OR the engine itself has idled that long.
    /// CONTRACT: `src/app/afk.rs::engine_is_idle` checks both clocks; `has_expired` checks only
    /// the run clock. Legacy `*_persistent=false` maps here (`engine_idle_from_ini`).
    Away,
    /// Kept for this many seconds after the engine's last page; `0` lets go as soon as a page
    /// has been drawn. UNIT: seconds; clamped `<= 86400`.
    Seconds(u64),
    /// Kept for the app's lifetime (never expires).
    /// WHY safe to keep the user's own Word/Excel: automation settings a render needs are taken
    /// and restored around each render (`src/engines/office_render.rs`), so an idle engine holds
    /// nothing from a render.
    Indefinite,
}

impl EngineIdle {
    pub fn as_str(self) -> String {
        match self {
            Self::Away => "away".to_string(),
            Self::Seconds(seconds) => sanitize_engine_idle_secs(seconds).to_string(),
            Self::Indefinite => "indefinitely".to_string(),
        }
    }

    /// The idle time a `config.ini` value names, or `None` for one that is
    /// neither a number of seconds nor a word for never letting go or for the AFK timer.
    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "away" | "until_away" | "until away" | "afk" => Some(Self::Away),
            "indefinite" | "indefinitely" | "forever" | "always" => Some(Self::Indefinite),
            other => other
                .parse::<u64>()
                .ok()
                .map(|seconds| Self::Seconds(sanitize_engine_idle_secs(seconds))),
        }
    }

    /// Whether an engine idle for `idle_for` has been kept as long as this setting allows.
    /// CONTRACT: `Away` ignores `idle_for` and returns `src/app/afk.rs::the_run_is_away()`
    /// (the run's `LAST_ACTIVITY_TICK_MS` vs `afk_timer_seconds`); `Seconds(n)` -> `idle_for >=
    /// n s`; `Indefinite` -> false.
    /// GOTCHA: production reaping uses `src/app/afk.rs::engine_is_idle`, which adds a per-engine
    /// cap (`idle_for >= afk_timer_seconds`) to `Away`; this method does not.
    pub fn has_expired(self, idle_for: Duration) -> bool {
        match self {
            Self::Away => crate::app::afk::the_run_is_away(),
            Self::Seconds(seconds) => idle_for >= Duration::from_secs(seconds),
            Self::Indefinite => false,
        }
    }
}

/// UNIT: seconds; clamps to `MAX_OFFICE_ENGINE_IDLE_SECS` (86400 = 1 day).
fn sanitize_engine_idle_secs(seconds: u64) -> u64 {
    seconds.min(MAX_OFFICE_ENGINE_IDLE_SECS)
}

/// UNIT: seconds; clamps hand-edited `afk_timer_seconds` to `MAX_AFK_TIMER_SECS` (86400).
/// `0` is kept: though the menu does not offer it, it means "go away as soon as the activity
/// clock starts" and is an intentional setting.
pub(super) fn sanitize_afk_timer_secs(seconds: u64) -> u64 {
    seconds.min(MAX_AFK_TIMER_SECS)
}

/// Backdrop a preview is composited over (or, for engine-drawn kinds, given as page
/// background). CONTRACT: `as_str`/`from_str` are the lowercase spelling; each setting offers
/// a subset in the tray (`src/shell/tray/ids.rs::BACKGROUND_CHOICES`,
/// `HTML_BACKGROUND_CHOICES`, `DDS_BACKGROUND_CHOICES`, `ZOOM_BACKGROUND_CHOICES`) and its
/// `sanitize_*_background` maps unoffered values back to the setting's default.
/// GOTCHA: `Transparent` leaves the layered window hit-through where pixels are unpainted; it
/// is never offered for the zoom band or `.dds` textures.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TransparentBackground {
    /// Let the desktop show through (unpainted pixels are click-through on layered windows).
    Transparent,
    Black,
    White,
    /// Alpha shown as grey squares — the backdrop that reads as "nothing here".
    Checkerboard,
}

impl TransparentBackground {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Transparent => "transparent",
            Self::Black => "black",
            Self::White => "white",
            Self::Checkerboard => "checkerboard",
        }
    }

    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "transparent" => Some(Self::Transparent),
            "black" => Some(Self::Black),
            "white" => Some(Self::White),
            "checkerboard" => Some(Self::Checkerboard),
            _ => None,
        }
    }
}

/// `Backdrop::Image` default — checkerboard, the alpha-as-squares backdrop.
/// CONTRACT: covers pictures, Magick PNGs, videos, audio cards, models, PDF/comic pages, text
/// frames/listings and Office/document pages (`src/formats/routing.rs::backdrop_of`). Exceptions
/// with their own setting: `.dds` (`DEFAULT_DDS_BACKGROUND`), design
/// (`DEFAULT_DESIGN_BACKGROUND`), vector (`DEFAULT_VECTOR_BACKGROUND`), fonts
/// (`DEFAULT_FONT_BACKGROUND`), HTML (`DEFAULT_HTML_BACKGROUND`).
/// WHY squares: alpha shown as squares cannot be mistaken for part of the picture as black can.
pub const DEFAULT_IMAGE_BACKGROUND: TransparentBackground = TransparentBackground::Checkerboard;

/// Zoom-band backdrop default: `Black` (never transparent).
/// CONTRACT: read only for a pinned picture that is zoomed past its window AND has no
/// transparent pixel (`src/ui/preview_window/pin_model.rs::pinned_band_backdrop`); a picture
/// with any transparency keeps its kind's backdrop instead (Transparent included). A band left
/// transparent would be click-through: the layered window is hit-tested by pixel shape.
/// WHY separate from `image_background`: the band is window chrome, not the file's alpha
/// question. Menu: `Image → Pin Mode → Zoom Background`; values `Black`, `White`, `Checkerboard`.
pub const DEFAULT_ZOOM_BACKGROUND: TransparentBackground = TransparentBackground::Black;

/// `Backdrop::Vector` default: checkerboard, for SVG (WebView2) and metafile/EPS (GDI replay)
/// drawings. A drawing brings no page of its own; WebView2 accepts only a colour, so the
/// wrapper page paints the squares itself
/// (`src/engines/webview_preview/pages.rs::frame_page`), keeping unpainted areas from looking
/// painted black.
pub const DEFAULT_VECTOR_BACKGROUND: TransparentBackground = TransparentBackground::Checkerboard;

/// `Backdrop::Font` default: `White` — a page a specimen is written on, not a transparency
/// backdrop. Ink follows the page (`src/engines/webview_preview/pages.rs::specimen_ink`):
/// dark on white/checkerboard, light on black, light with shadow on transparent.
pub const DEFAULT_FONT_BACKGROUND: TransparentBackground = TransparentBackground::White;

/// `Backdrop::Dds` default: `White`. Texture alpha is often a mask, height, roughness or an
/// unfilled channel rather than transparency (`src/readers/dds_image.rs`), so a texture is
/// drawn over a page, not a hole. Menu offers only `Black`/`White`; `Transparent` and
/// `Checkerboard` sanitize to this (`sanitize_dds_background`).
pub const DEFAULT_DDS_BACKGROUND: TransparentBackground = TransparentBackground::White;

/// `Backdrop::Design` default: checkerboard — a design preview is the file's merged/flattened
/// picture (or an engine page), and its transparency is the document's own, as a picture's is.
pub const DEFAULT_DESIGN_BACKGROUND: TransparentBackground = TransparentBackground::Checkerboard;

/// `Backdrop::Html` default: `White`. An HTML page brings its own markup/styles; what is
/// behind it is only something to read it against. Menu offers `White`, `Black`,
/// `Checkerboard` (`src/shell/tray/ids.rs::HTML_BACKGROUND_CHOICES`); `Transparent` is never
/// offered and sanitizes to `White`.
pub const DEFAULT_HTML_BACKGROUND: TransparentBackground = TransparentBackground::White;

/// Clamps `dds_background`: `Black`/`White` kept; `Transparent`/`Checkerboard` (unoffered,
/// e.g. legacy or hand-edited) -> `DEFAULT_DDS_BACKGROUND` (`White`).
pub fn sanitize_dds_background(background: TransparentBackground) -> TransparentBackground {
    match background {
        TransparentBackground::Black | TransparentBackground::White => background,
        TransparentBackground::Transparent | TransparentBackground::Checkerboard => {
            DEFAULT_DDS_BACKGROUND
        }
    }
}

/// Clamps `html_background`: `Black`/`White`/`Checkerboard` kept; `Transparent` (unoffered,
/// e.g. a hand-edited or legacy `config.ini` value) -> `DEFAULT_HTML_BACKGROUND` (`White`).
pub fn sanitize_html_background(background: TransparentBackground) -> TransparentBackground {
    match background {
        TransparentBackground::Black
        | TransparentBackground::White
        | TransparentBackground::Checkerboard => background,
        TransparentBackground::Transparent => DEFAULT_HTML_BACKGROUND,
    }
}

/// Clamps `zoom_background`: `Black`/`White`/`Checkerboard` kept; `Transparent` (not offered —
/// a zoomed opaque band must not be click-through) -> `DEFAULT_ZOOM_BACKGROUND` (`Black`).
/// XREF: `src/shell/tray/ids.rs::ZOOM_BACKGROUND_CHOICES`.
pub fn sanitize_zoom_background(background: TransparentBackground) -> TransparentBackground {
    match background {
        TransparentBackground::Black
        | TransparentBackground::White
        | TransparentBackground::Checkerboard => background,
        TransparentBackground::Transparent => DEFAULT_ZOOM_BACKGROUND,
    }
}

/// `config.ini` prefix separating a `theme` folder file from a bundled theme name:
/// `custom:light` = file `light.tmTheme`, plain `light` = Atom One Light regardless of folder
/// contents (`TextTheme::resolve` checks this prefix before built-in names).
const CUSTOM_THEME_PREFIX: &str = "custom:";

/// Interned names backing [`TextTheme::custom`]: one `&'static str` per distinct name.
/// GOTCHA: entries are `Box::leak`ed and live for the process (bounded by distinct theme
/// names); without interning every menu/reload read would leak another copy.
static CUSTOM_THEME_NAMES: Lazy<Mutex<HashSet<&'static str>>> =
    Lazy::new(|| Mutex::new(HashSet::new()));

/// Syntax theme for painted text previews and pin chrome.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum TextTheme {
    /// Bundled Atom One Light (`light`).
    Light,
    /// Bundled One Dark Pro (`dark`).
    Dark,
    /// A `.tmTheme` file in the `theme` folder, by its on-disk stem; construct via
    /// `TextTheme::custom` to intern the name.
    Custom(&'static str),
}

impl TextTheme {
    /// How the theme is written in `config.ini`.
    pub fn as_str(self) -> String {
        match self {
            Self::Light => "light".to_string(),
            Self::Dark => "dark".to_string(),
            Self::Custom(name) => format!("{CUSTOM_THEME_PREFIX}{name}"),
        }
    }

    /// Interns `name` and returns `Custom(&'static str)` for it (same pointer for the same
    /// name). WHY: menus and config reloads re-resolve names and `Box::leak` is
    /// process-lifetime, so unlimited fresh strings would leak. GOTCHA: does not check the
    /// folder; caller passes the folder-resolved name or the as-written name for a missing file.
    /// Poisoned `CUSTOM_THEME_NAMES` lock is recovered via `into_inner`.
    pub fn custom(name: &str) -> Self {
        let mut names = match CUSTOM_THEME_NAMES.lock() {
            Ok(names) => names,
            Err(poisoned) => poisoned.into_inner(),
        };
        if let Some(name) = names.get(name).copied() {
            return Self::Custom(name);
        }

        let name: &'static str = Box::leak(name.to_string().into_boxed_str());
        names.insert(name);
        Self::Custom(name)
    }

    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "light" | "atom one light" | "atom-one-light" => Some(Self::Light),
            "dark" | "one dark pro" | "one-dark-pro" => Some(Self::Dark),
            _ => None,
        }
    }

    /// Resolves a `config.ini` `theme` value; `None` means caller keeps the held theme.
    /// ORDER: (1) `custom:<name>` — trimmed; empty name -> `None`; non-empty is folder-resolved
    /// via `src/config/theme_files.rs::find` or kept as written so a missing file's choice
    /// survives -> `Some(Custom)`; (2) bundled names via `from_str` (`light`/`atom one light`/
    /// `atom-one-light`, `dark`/`one dark pro`/`one-dark-pro`); (3) `theme_files::find(value)`
    /// (optional `.tmTheme`, case-insensitive) -> `Some(Custom)`; else `None`.
    pub(super) fn resolve(value: &str) -> Option<Self> {
        let value = value.trim();

        if let Some(name) = value.strip_prefix(CUSTOM_THEME_PREFIX) {
            let name = name.trim();
            if name.is_empty() {
                return None;
            }

            // Folder spelling wins (the menu lists it); an unknown name is kept as written so
            // the choice survives a temporarily missing file.
            let name = theme_files::find(name).unwrap_or_else(|| name.to_string());
            return Some(Self::custom(&name));
        }

        if let Some(built_in) = Self::from_str(value) {
            return Some(built_in);
        }

        theme_files::find(value).map(|name| Self::custom(&name))
    }
}

/// How a Markdown file is laid out in the painted text preview
/// (`src/text/text_preview/document.rs`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum MarkdownMode {
    /// Render the Markdown document structure (headings, lists, emphasis); default.
    Rendered,
    /// Show the markup itself with syntax highlighting, like any other source file.
    Source,
}

impl MarkdownMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Rendered => "rendered",
            Self::Source => "source",
        }
    }

    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "rendered" | "render" | "document" => Some(Self::Rendered),
            "source" | "raw" | "highlighted" | "highlighted source" => Some(Self::Source),
            _ => None,
        }
    }
}

/// A kind of preview (`Preview Types` gate).
/// CONTRACT: a gate is not a file list — it only controls whether previews of the kind may be
/// shown; extension lists are untouched, so off then on restores the previous configuration.
/// GOTCHA: `Libre`, `Magick`, `Peazip`, `Calibre` (last four variants) have no `Preview Types`
/// row: each is the engine-drawn half of a base kind (page, picture, listing, book) and shares
/// that kind's gate (`enabled_in`). Rows listed by the submenu (`src/shell/tray/menus.rs`):
/// Images, Videos, Audio, Text, Ebook, Archives, Document, Vector, Fonts, Design, Models.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PreviewType {
    Images,
    Videos,
    /// Sound files: an audio card with playback behind it; played by the Windows media engine
    /// where its registered decoders handle the format, by FFmpeg's `ffplay` otherwise — a
    /// per-file machine answer, not a user choice. XREF: `src/formats/audio_formats.rs` (list),
    /// `src/readers/audio_track.rs` (probe/player pick), `src/text/audio_preview.rs` (card).
    Audio,
    Text,
    /// PDF pages and comic containers (`DEFAULT_EBOOK_EXTENSIONS`): read and drawn here, not by
    /// an engine — PDF via Windows.Data.Pdf (`src/readers/pdf_preview.rs`), comics as a decoded
    /// first plate (`src/readers/comic_preview.rs`). `Calibre` is the engine half of this gate.
    Ebook,
    Archives,
    /// Office documents (Word/Excel/PowerPoint, `DEFAULT_OFFICE_EXTENSIONS`), previewed as a
    /// page by the owning app or an installed engine. GOTCHA: the engine is not machine-only —
    /// `office_engine` + `office_fallback` choose it, then per-document readability/availability
    /// decides (`src/formats/office_formats.rs::page_engine`, `for_document`). `Libre` is its
    /// engine-drawn half.
    Document,
    /// Font files: a specimen page this app builds and WebView2 draws (`WebPage::FontSpecimen`),
    /// one of three browser-drawn kinds (Vector SVG, Fonts, HTML pages while `render_html`).
    /// No WebView2 runtime -> no font preview (`Reader::WebView2` unavailable); gate
    /// `font_preview_enabled`. XREF: `src/engines/webview_preview/pages.rs::font_page`,
    /// `src/readers/font_preview/specimen.rs::SPECIMEN_WIDTH`.
    Fonts,
    /// Design documents and projects, previewed from the format's merged/flattened picture (or
    /// an engine-drawn page when present; `src/ui/preview_window/load.rs::load_design_preview`)
    /// rather than from layers. Own gate (`design_preview_enabled`), own backdrop
    /// (`design_background`), own scale — not the picture gate even though the preview is one.
    Design,
    /// Vector drawings — SVG documents, Windows metafiles (EMF/WMF), and the preview an EPS
    /// file carries — drawn rather than decoded: SVG by WebView2
    /// (`src/engines/webview_preview/pages.rs::frame_page`), the rest by GDI drawing-layer
    /// replay (`NativeJob::Metafile`), so sharp at any requested size.
    /// GOTCHA: SVG/SVGZ live in `DEFAULT_VECTOR_EXTENSIONS`, not the image list, since their
    /// switch is this one; an `svg` a user adds to the image list is still claimed as `Vector`
    /// (`src/formats/routing.rs::claim_images`). XREF: `src/readers/svg_preview.rs`.
    Vector,
    /// 3D models — meshes, CAD exchanges, point clouds, scientific datasets — drawn only by an
    /// installed f3d: a scene cannot be decoded to a frame without a renderer, so this is the
    /// one whole kind whose only reader is an engine (`Reader::F3d`). Own switch
    /// (`f3d_preview_enabled`) and own `Preview Types → 3D` row. XREF:
    /// `DEFAULT_F3D_EXTENSIONS` (`src/formats/lists/built_ins.rs`),
    /// `src/formats/f3d_render.rs::model_box`.
    Models,
    /// Documents handed to an installed LibreOffice rather than read here — CorelDRAW above
    /// all, plus word processors, spreadsheets, presentations and drawings with no reader here;
    /// output is a page. XREF: `src/formats/libre_formats.rs` (list),
    /// `src/engines/libreoffice_render.rs` (reader `Reader::LibreOffice`).
    /// It is the engine-drawn half of `Document` and shares its gate
    /// (`document_preview_enabled`); no `Preview Types` row of its own.
    Libre,
    /// Pictures converted by an installed ImageMagick. Files: `[magick]` list entries
    /// (`DEFAULT_MAGICK_EXTENSIONS`) no other reader opens, plus `[image]` pictures whose
    /// native/WIC decode fails (camera raws, `heic`, `jxl`, `cur` — a machine without the
    /// extension package). Output is a PNG drawn as a picture: picture scale, `image_background`,
    /// image cache. XREF: `src/formats/magick_formats.rs`,
    /// `src/engines/imagemagick_render.rs`.
    /// It is the engine half of `Images` and shares its gate (`image_preview_enabled`); no
    /// `Preview Types` row of its own.
    Magick,
    /// Archives listed by an installed PeaZip — cab, iso, disk images, installers, single-stream
    /// compressors no reader here has. Output is the archive's table of contents drawn as the
    /// usual listing page. GOTCHA: single-stream `br`/`bcm`/`lpaq8` have no listing tool — one
    /// member is synthesized from the file name with no size (requires the backend exe present).
    /// XREF: `src/formats/peazip_formats.rs`, `src/engines/peazip_render.rs`.
    /// It is the engine half of `Archives` and shares its gate (`archive_preview_enabled`); no
    /// `Preview Types` row of its own.
    Peazip,
    /// Books converted by an installed Calibre — Kindle/Mobipocket, EPUB, FB2, LIT, LRF, PML, SNB,
    /// TCR, HTMLZ, DjVu and other formats the PDF reader does not open. Output is a PDF of the
    /// book, drawn at the `Ebook` kind's scale/backdrop and kept in
    /// `src/engines/document_cache.rs`. XREF: `src/formats/calibre_formats.rs`,
    /// `src/engines/calibre_render.rs`.
    /// It is the engine half of `Ebook` and shares its gate (`ebook_preview_enabled`); no
    /// `Preview Types` row of its own.
    Calibre,
}

impl PreviewType {
    /// Whether this kind may be shown under the live configuration (`CONFIG` locked).
    /// GOTCHA: a poisoned lock falls back to `true` (enabled).
    pub fn enabled(self) -> bool {
        crate::CONFIG
            .lock()
            .map(|config| self.enabled_in(&config))
            .unwrap_or(true)
    }

    /// Whether this kind is switched on in `config`.
    /// CONTRACT: the four engine halves share their base kind's gate — `Images|Magick` ->
    /// `image_preview_enabled`, `Ebook|Calibre` -> `ebook_preview_enabled`, `Archives|Peazip` ->
    /// `archive_preview_enabled`, `Document|Libre` -> `document_preview_enabled`; the rest map
    /// 1:1 to their own `*_preview_enabled` bool.
    pub fn enabled_in(self, config: &AppConfig) -> bool {
        match self {
            Self::Images | Self::Magick => config.image_preview_enabled,
            Self::Videos => config.video_preview_enabled,
            Self::Audio => config.audio_preview_enabled,
            Self::Text => config.text_preview_enabled,
            Self::Ebook | Self::Calibre => config.ebook_preview_enabled,
            Self::Archives | Self::Peazip => config.archive_preview_enabled,
            Self::Document | Self::Libre => config.document_preview_enabled,
            Self::Fonts => config.font_preview_enabled,
            Self::Design => config.design_preview_enabled,
            Self::Vector => config.vector_preview_enabled,
            Self::Models => config.f3d_preview_enabled,
        }
    }

    /// Sets the same field `enabled_in` reads; engine halves write their base kind's switch.
    pub fn set_enabled_in(self, config: &mut AppConfig, enabled: bool) {
        match self {
            Self::Images | Self::Magick => config.image_preview_enabled = enabled,
            Self::Videos => config.video_preview_enabled = enabled,
            Self::Audio => config.audio_preview_enabled = enabled,
            Self::Text => config.text_preview_enabled = enabled,
            Self::Ebook | Self::Calibre => config.ebook_preview_enabled = enabled,
            Self::Archives | Self::Peazip => config.archive_preview_enabled = enabled,
            Self::Document | Self::Libre => config.document_preview_enabled = enabled,
            Self::Fonts => config.font_preview_enabled = enabled,
            Self::Design => config.design_preview_enabled = enabled,
            Self::Vector => config.vector_preview_enabled = enabled,
            Self::Models => config.f3d_preview_enabled = enabled,
        }
    }
}

/// What holding the trigger key does to previews (`Preview Mode → Trigger Key`).
/// CONTRACT: `Disable` = hold to stop previews; `Enable` = hold to allow them. Ignored when
/// `trigger_key_enabled` is false; the hook computes `previews_allowed = !trigger_key_enabled ||
/// mode.allows_previews(down)` and, when `previews_allowed` is false while the hover gate is
/// on, also ends a standing pin (`the_key_takes_the_pin_down`,
/// `src/shell/explorer_hook/main_loop.rs`). GOTCHA: `down` is forced false in `Disable` mode
/// while a pin is up and `trigger_key_affect_pin_mode` is off (`trigger_key_muted_by_pin`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum TriggerKeyMode {
    /// Hold the key to suppress previews (default).
    Disable,
    /// Hold the key to show previews; key up keeps them stopped.
    Enable,
}

impl TriggerKeyMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Disable => "disable",
            Self::Enable => "enable",
        }
    }

    /// Whether previews are allowed for `trigger_key_down` under this mode.
    /// CONTRACT: `Disable` -> `!trigger_key_down`; `Enable` -> `trigger_key_down`.
    pub fn allows_previews(self, trigger_key_down: bool) -> bool {
        match self {
            Self::Disable => !trigger_key_down,
            Self::Enable => trigger_key_down,
        }
    }

    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "disable" | "disables" | "off" | "hold to disable" => Some(Self::Disable),
            "enable" | "enables" | "on" | "hold to enable" => Some(Self::Enable),
            _ => None,
        }
    }
}

/// Where a hovered sound starts playing.
///
/// Four answers for the needle drop: the remembered position, the start, the middle, or a
/// random point. Hovered sounds only; pinned sounds read `pin_mode_audio_seek`
/// (`DEFAULT_PIN_MODE_AUDIO_SEEK`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum AudioSeek {
    /// Resume where this app last left the sound.
    ///
    /// The only memory-backed mode: position is kept in memory for the run and under the temp
    /// folder across runs (`src/readers/audio_seek.rs::start_position`). A file with no
    /// remembered position starts at 0; a remembered position past a shortened file is clamped
    /// to 99% of its length. Other modes neither read nor write the memory.
    Remember,
    /// Start at 0.
    Start,
    /// Start at half the file's length; unknown duration starts at 0.
    Middle,
    /// Start at a random fraction of the file; unknown duration starts at 0.
    Random,
}

impl AudioSeek {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Remember => "remember",
            Self::Start => "start",
            Self::Middle => "middle",
            Self::Random => "random",
        }
    }

    /// Parse a trimmed, case-insensitive `config.ini` spelling; `None` for an unknown name
    /// (the caller keeps the held setting).
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "remember" | "resume" | "last" | "last position" => Some(Self::Remember),
            "start" | "beginning" | "from start" | "from the start" => Some(Self::Start),
            "middle" | "half" | "halfway" | "from middle" | "from the middle" => Some(Self::Middle),
            "random" | "shuffle" | "anywhere" => Some(Self::Random),
            _ => None,
        }
    }
}

/// Default start for a hovered sound: `AudioSeek::Remember` (player-like resume). Pinned
/// sounds default to `DEFAULT_PIN_MODE_AUDIO_SEEK` instead.
pub const DEFAULT_AUDIO_SEEK: AudioSeek = AudioSeek::Remember;

/// Top of the bass band a sound card's beat mark and ripples follow (`beat_hz`).
/// UNIT: hertz; bottom fixed at `MIN_BEAT_HZ` (20); top clamped to `MIN_BEAT_HZ..=MAX_BEAT_HZ`
/// by `sanitize_beat_hz`. Applies to hovered and pinned sound cards alike.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BeatHz {
    /// Top of the band, in hertz; bottom is `MIN_BEAT_HZ`. `as_str`/`from_str` clamp; `top`
    /// returns the stored value.
    Top(u32),
    /// No band: `audio_meter::readings` returns beat 0 and no ripples are driven.
    Off,
}

impl BeatHz {
    pub fn as_str(self) -> String {
        match self {
            Self::Top(hz) => sanitize_beat_hz(hz).to_string(),
            Self::Off => "off".to_string(),
        }
    }

    /// Parse trimmed, case-insensitive `off` or a decimal Hz value (clamped by
    /// `sanitize_beat_hz`); `None` for anything else.
    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "off" => Some(Self::Off),
            other => other
                .parse::<u32>()
                .ok()
                .map(|hz| Self::Top(sanitize_beat_hz(hz))),
        }
    }

    /// Stored band top in Hz, or `None` for `Off` (not sanitized).
    pub fn top(self) -> Option<u32> {
        match self {
            Self::Top(hz) => Some(hz),
            Self::Off => None,
        }
    }
}

fn sanitize_beat_hz(hz: u32) -> u32 {
    hz.clamp(MIN_BEAT_HZ, MAX_BEAT_HZ)
}

/// Default beat band: `Top(250)` Hz with bottom fixed at `MIN_BEAT_HZ` (20).
pub const DEFAULT_BEAT_HZ: BeatHz = BeatHz::Top(250);

/// Default start for a pinned sound: `AudioSeek::Start` — unlike a hover's `Remember`.
///
/// A pin reads its own seek setting, so `Start` ignores and never writes the hover memory;
/// choosing `Remember` here uses the same persisted memory (`position_is_remembered` in
/// `src/ui/preview_window/audio_engine.rs`).
pub const DEFAULT_PIN_MODE_AUDIO_SEEK: AudioSeek = AudioSeek::Start;

/// How far a preview is kept clear of the item it is about.
///
/// The avoid region comes from the item's text boxes
/// (`src/shell/explorer_hook/views.rs::HoveredItem::avoid_box`); a missing text region falls
/// back to the item's own bounds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AvoidMode {
    /// No avoid region: pointer previews use the position mode alone.
    ///
    /// GOTCHA: a keyboard preview treats `Off` as `Filename`, since with no cursor position
    /// alone centres on the item (`keyboard_avoid_box`).
    Off,
    /// The name's drawn box only (cut to the drawn name width), so the rest of the Name
    /// column may be covered.
    Filename,
    /// The whole Name box (`ItemText::name`: Name column of `Details`, name above path in
    /// `Content`, label under an icon); column-cleared only in row views.
    FilenameColumn,
    /// Every text box the item draws: name plus the columns beside it (`ItemText::all`).
    Details,
}

impl AvoidMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Off => "off",
            Self::Filename => "filename",
            Self::FilenameColumn => "filename_column",
            Self::Details => "details",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown name.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "off" | "none" | "don't avoid" | "dont avoid" => Some(Self::Off),
            "filename" | "name" | "avoid filename" => Some(Self::Filename),
            "filename_column" | "filename column" | "name column" | "avoid filename column" => {
                Some(Self::FilenameColumn)
            }
            "details" | "all" | "avoid details" => Some(Self::Details),
            _ => None,
        }
    }
}

/// Default avoid mode: `AvoidMode::Filename` (the drawn name box).
pub const DEFAULT_AVOID_MODE: AvoidMode = AvoidMode::Filename;

/// Default `false` = `Best Position` (room-based placement); `true` = `Follow Cursor`
/// (`follow_cursor`, hover placement only; tray `Position`).
pub const DEFAULT_FOLLOW_CURSOR: bool = false;

/// Default `false`. When on, hover placement skips position and avoid rules: a pointer hover is
/// sized against the whole work area and placed in the largest cursor-free half-plane (still at
/// least `POINTER_STANDOFF_PIXELS` from the pointer); a keyboard hover is centred in the work
/// area. Pins are unaffected; the waiting/probing spinner keeps its corner placement.
/// XREF: src/ui/preview_window/layout.rs::compute_mouse_layout, compute_keyboard_layout
pub const DEFAULT_BYPASS_PLACEMENT: bool = false;

/// Default `false`: the trigger key does not reach a pinned preview. When on, holding the
/// trigger key in `Disable` mode also closes a standing pin (only while `hover_gate_allows()`
/// is true — not in `PinOnly` or with the hover gate off — and `trigger_key_enabled` is set);
/// no effect in `Enable` mode.
/// Tray: `Preview Mode → Trigger Key → Affect Pin Mode` (the `Hold to Disable Preview` wording
/// does not cover the reverse mode).
pub const DEFAULT_TRIGGER_KEY_AFFECT_PIN_MODE: bool = false;

/// Default `true`: a pinned window stays above normal windows (`pin_always_on_top_for`).
pub const DEFAULT_PIN_ALWAYS_ON_TOP: bool = true;

/// Default `false`. When on, the tray `Always on Top` setting also drives detached windows; when
/// off, a detached window keeps its own remembered value
/// (`src/ui/preview_window/pin_lifecycle.rs::pin_always_on_top_for`). Tray:
/// `Pin Mode → Always on Top → Shared Across Windows`.
pub const DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW: bool = false;

/// Default `true`: a pin follows the listing (`Pin Mode → Update Preview → Follow Selection`):
/// a clicked or keyboard-selected file replaces the pin's file in place; a file that cannot be
/// shown leaves the current file (`src/shell/explorer_hook/main_loop.rs`).
pub const DEFAULT_PIN_UPDATE_ENABLED: bool = true;

/// Default `false`: pointer hover does not update a pin. Effective only as
/// `pin_update_on_hover && hover_gate_allows()` (`pin_update_follows_hover` in
/// `src/shell/explorer_hook/main_loop.rs`, whose `preview_enabled` argument is the hover gate);
/// the tray row is greyed while `pin_update_enabled` is off.
pub const DEFAULT_PIN_UPDATE_ON_HOVER: bool = false;

/// Default `true`: an update raises the pin to the front of its band without taking focus.
/// GOTCHA: only non-always-on-top, non-collapsed pins are raised; the tray row is greyed while
/// `pin_update_enabled` is off (`src/ui/preview_window/pin_lifecycle.rs::a_pin_may_hold_the_front`).
pub const DEFAULT_PIN_UPDATE_MOVE_TO_TOP: bool = true;

/// Default `true`: a double-click on a pinned window centres it on the work area of the screen
/// holding its middle, keeping its size (`centre_pinned_window`; a moved window gives up any
/// maximize, `pin_restore_box`). When `pin_double_click_reset_size` is also on, the reset takes
/// precedence and also centres. With this `false`, double-click starts a drag instead.
pub const DEFAULT_PIN_DOUBLE_CLICK_CENTER: bool = true;

/// Default `true`: a double-click (requires `pin_double_click_center`) resets the pin to the size
/// a fresh take-up of the file would get under its kind's scaling setting, and centres it
/// (`src/ui/preview_window/pin_geometry.rs::reset_pinned_size`). Off, double-click is the centre
/// move alone; a hand-dragged size stays.
pub const DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE: bool = true;

/// Default `true`: when a pin is minimized to the bubble or the taskbar, pause its video at the
/// current second and resume there on restore. Tray: `Preview Settings → Video → Pin Mode →
/// Pause on Minimize` (`src/ui/preview_window/pin_bubble.rs::settle_bubble_playback`).
pub const DEFAULT_PIN_PAUSE_VIDEO: bool = true;

/// Default `true`, same rule for a pinned sound (`Preview Settings → Audio → Pin Mode → Pause on
/// Minimize`): an FFmpeg player is ended and relaunched at the saved second on restore; a
/// Windows-engine sound is paused in place.
pub const DEFAULT_PIN_PAUSE_AUDIO: bool = true;

/// Default `false`: plain right-click opens the pin menu. When on, `Ctrl`+right-click opens the
/// menu and a plain right-click navigates the body: left ninth = previous file, right ninth =
/// next file, middle = toggle maximize (`src/ui/preview_window/pin_menu.rs::pin_right_click_answer`).
/// GOTCHA: navigation never applies to the caption, a sound card, a text/archive page's text, a
/// Full Mode Chromium PDF body, or the seek/transport bar; 3D model bands go to the model viewer.
/// Tray: `Pin Mode → QoL → Plain Right Click Navigates`.
pub const DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU: bool = false;

/// Which windows the pin-mode shortcut (the pin key) reaches beyond the focused pin
/// (`Pin Mode → Shortcuts`).
///
/// `Global`: any foreground window. `ExplorerOnly`: only while a supported listing is in front
/// (`src/shell/window_classes.rs::the_foreground_is_explorer` -> `a_listing_is_previewed`:
/// Explorer folder window, desktop icon view, Common Item Dialog, Everything, Q-Dir, Arke,
/// rustyfiles, other GPUI apps; Explorer folder and desktop have no switch, the rest are each
/// gated by their own preview switch). `InFocusOnly` (default): a listing must also be followed
/// (`pin_update_enabled`) and have a focused item in its file view — toolbar, navigation pane,
/// address/search bar, title bar and an empty folder do not count
/// (`app::seam::PIN_LISTING_ITEM_FOCUSED`) — in `Pin Mode Only` and `Both Mode` alike.
/// Raising a pin from a hovered file in a foreground listing works in both `ExplorerOnly` and
/// `InFocusOnly`.
///
/// INVARIANT: a focused pin always answers its own key in every mode; the mode only extends that
/// reach to an unfocused pin. A detached window is immune to all three; an unfocused
/// always-on-top pin is reached only when `pin_shortcuts_global_mode_affect_always_on_top` is
/// on (`src/ui/preview_window/pin_lifecycle.rs::shortcut_reaches_the_pin`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinShortcutsMode {
    /// The pin key answers a standing pin (or restores a bubble) from anywhere on the desktop.
    Global,
    /// The pin key answers an unfocused pin only while a supported listing is in front.
    ExplorerOnly,
    /// The pin key answers a standing pin only while the pin or bubble holds the keyboard, or a
    /// foreground listing has a followed focused item in its file view.
    InFocusOnly,
}

impl PinShortcutsMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Global => "global",
            Self::ExplorerOnly => "explorer_only",
            Self::InFocusOnly => "in_focus_only",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown mode.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "global" | "global_mode" | "global mode" => Some(Self::Global),
            "explorer_only" | "explorer only" | "explorer-only" | "explorer" => {
                Some(Self::ExplorerOnly)
            }
            "in_focus_only" | "in-focus_only" | "in focus only" | "in-focus only" | "in_focus"
            | "in-focus" | "in focus" => Some(Self::InFocusOnly),
            _ => None,
        }
    }
}

/// Default shortcut reach: `PinShortcutsMode::InFocusOnly` (see `PinShortcutsMode` for listing and
/// file-view rules).
pub const DEFAULT_PIN_SHORTCUTS_MODE: PinShortcutsMode = PinShortcutsMode::InFocusOnly;

/// Default `false`: legacy `Global Mode` mirror (tray `Pin Mode → Shortcuts → Global Mode`). On,
/// the pin key closes a standing pin or restores a bubble from anywhere, in `Pin Mode Only` and
/// `Both Mode` alike. Detached/always-on-top bounds apply only to the `shortcut_reach` half
/// (`src/ui/preview_window/pin_lifecycle.rs::shortcut_reaches_the_pin`, the whole reach of
/// `pin_key_closes_the_pin`); `pin_key_restores_bubble`'s `listing_reaches`
/// (`mode != InFocusOnly && explorer_focused`) is true even for a detached window or an
/// always-on-top pin with `Affect Always On Top` off.
/// GOTCHA: `AppConfig::pin_shortcuts_mode_in_force` ORs this bool in, so a hand-edited `true`
/// forces `Global` over `pin_shortcuts_mode` (`src/config/config/app_config.rs`).
pub const DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE: bool = false;

/// Default `false`: legacy `Explorer Only` mirror (tray `Pin Mode → Shortcuts → Explorer Only`).
/// Runtime reach never reads this field (it reads `AppConfig::pin_shortcuts_mode_in_force`); the
/// tray setter writes it in step with `pin_shortcuts_mode`, and ini load uses it only to seed a
/// missing `pin_shortcuts_mode` (`src/config/config/ini_mapping.rs`,
/// `src/shell/tray/commands/setters.rs::set_pin_shortcuts_mode`).
pub const DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY: bool = false;

/// Default `true`: the shortcut mode also reaches an unfocused `Always on Top` pin
/// (`src/ui/preview_window/pin_lifecycle.rs::global_mode_reaches_the_pin`); off, such a pin
/// answers only while focused. Detached windows remain immune. Tray: `Pin Mode → Shortcuts →
/// Affect Always On Top`.
pub const DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP: bool = true;

/// Default `false`. Off, a media pin's play/pause Space and a Chromium PDF page's Space stay the
/// file's; on, the pin key wins where they collide and those conflicting shortcuts are disabled.
/// A text field's Space (find bar, playlist search) is typing and is never taken.
/// XREF: src/ui/preview_window/pin_lifecycle.rs::pin_shortcuts_prioritize,
/// src/shell/key_input.rs::pin_shortcut_is_the_pins_in_a_document
pub const DEFAULT_PIN_SHORTCUTS_PRIORITIZE: bool = false;

/// Which files a pinned window's previous/next walk steps through (`Pin Mode → Navigation`).
///
/// The walk is the pin's folder, anchored on the first file pinned
/// (`src/ui/preview_window/pin_navigation.rs::list_for`). Categories are used instead of kinds
/// so camera raw and JPEG are both pictures and converter provenance does not change the walk
/// (`src/formats/routing.rs::nav_category`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinNavFileTypes {
    /// Every file `kind_of_name` claims in the folder, whatever kind
    /// (`src/formats/routing.rs::kind_of_name`: name-only `Asked::Name`, no video content probe;
    /// `.ts`/`.mts` claimed as `Videos` by list membership).
    All,
    /// Only files whose `src/formats/routing.rs::nav_category` equals the anchor's (images, video,
    /// audio, documents, archives, text, fonts, design).
    Category,
}

impl PinNavFileTypes {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::All => "all",
            Self::Category => "category",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown value.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "all" | "every" | "all files" | "all file types" => Some(Self::All),
            "category" | "same" | "same category" | "same type" => Some(Self::Category),
            _ => None,
        }
    }
}

/// Default for image-anchored walks: `Category` (pictures only; a photo never steps into a
/// film). Tray: `Pin Mode → Navigation → Image`.
pub const DEFAULT_PIN_NAV_IMAGE: PinNavFileTypes = PinNavFileTypes::Category;
/// Default for video-anchored walks: `Category` (videos only). Tray: `Pin Mode → Navigation →
/// Video`.
pub const DEFAULT_PIN_NAV_VIDEO: PinNavFileTypes = PinNavFileTypes::Category;
/// Default for audio-anchored walks: `Category` (sounds only).
/// GOTCHA: while a pinned sound's playlist band is open, audio walks are forced to `Category`
/// regardless of `pin_nav_audio` (`src/ui/preview_window/pin_navigation.rs::nav_mode_for`).
/// Tray: `Pin Mode → Navigation → Audio`.
pub const DEFAULT_PIN_NAV_AUDIO: PinNavFileTypes = PinNavFileTypes::Category;
/// Default for all other anchors (documents, archives, text, fonts, design): `All` — every
/// previewable file, so a document walks end to end. Tray: `Pin Mode → Navigation → Others`.
pub const DEFAULT_PIN_NAV_OTHERS: PinNavFileTypes = PinNavFileTypes::All;

/// Default `enter` (`Enter`): opens the focused pin's file in its default app and ends the pin
/// (`src/ui/preview_window/window_proc.rs::pin_open_key_presses`). Same binding grammar as
/// `pin_key`/`toggle_key` (`src/shell/key_binding.rs`).
/// GOTCHA: plain `Return` is also the playlist band's play-row key when a row is picked.
pub const DEFAULT_PIN_OPEN_KEY: &str = "enter";

/// How much a pinned window's caption says after the file's name (`Information → Verbosity →
/// Pin Mode`).
///
/// Read on every paint of the strip, so a pin already up reflects a change immediately
/// (`src/ui/preview_window/paint.rs`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinInfoMode {
    /// Filename only.
    FilenameOnly,
    /// Filename plus kind, size, video length and pixel dimensions where available.
    Standard,
    /// Standard plus aspect ratio, video codec/frame rate/average bitrate, picture pixel
    /// format/bit depth, EXIF summary and modified date.
    Verbose,
}

impl PinInfoMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::FilenameOnly => "filename_only",
            Self::Standard => "standard",
            Self::Verbose => "verbose",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown mode.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "filename_only" | "filename only" | "name" | "off" | "none" => Some(Self::FilenameOnly),
            "standard" | "default" | "normal" => Some(Self::Standard),
            "verbose" | "full" | "detailed" => Some(Self::Verbose),
            _ => None,
        }
    }
}

/// Default `PinInfoMode::Standard`: the caption says what the file is and how large it is.
pub const DEFAULT_PIN_INFO_MODE: PinInfoMode = PinInfoMode::Standard;

/// Facts shown after the file's name by hover chrome, chrome bar and Info Panel alike
/// (`Information → Verbosity → Hover Preview`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum HoverInfoMode {
    /// Kind, size, video length, resolution.
    Standard,
    /// Standard plus aspect ratio, video codec/frame rate/average bitrate, picture pixel
    /// format/bit depth, EXIF summary and modified date.
    Verbose,
    /// Verbose plus creation and access dates and the metadata rows of every enabled metadata
    /// family. Tray label: `More Verbose`.
    ExtremelyDetailed,
}

impl HoverInfoMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Standard => "standard",
            Self::Verbose => "verbose",
            Self::ExtremelyDetailed => "extremely_detailed",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown mode.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "standard" | "default" | "normal" => Some(Self::Standard),
            "verbose" | "full" | "detailed" => Some(Self::Verbose),
            "extremely_detailed" | "extremely detailed" | "extremely-detailed" | "extreme"
            | "max" => Some(Self::ExtremelyDetailed),
            _ => None,
        }
    }
}

/// Default `HoverInfoMode::Standard` for the hover chrome bar and Info Panel.
pub const DEFAULT_HOVER_INFO_MODE: HoverInfoMode = HoverInfoMode::Standard;

/// How a hover preview's `Info Panel` lays out the file's details (`Information → Info Panel →
/// Columns`): one line or one to five columns.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum InfoPanelMode {
    /// One line across the preview width, like the chrome bar. The tray offers it only on the
    /// horizontal side; `for_vertical` coerces a configured vertical value to `OneColumn`.
    SingleLine,
    OneColumn,
    TwoColumns,
    ThreeColumns,
    FourColumns,
    FiveColumns,
}

impl InfoPanelMode {
    /// Modes in tray order for the horizontal (top/bottom) side.
    pub const ALL: [InfoPanelMode; 6] = [
        Self::SingleLine,
        Self::OneColumn,
        Self::TwoColumns,
        Self::ThreeColumns,
        Self::FourColumns,
        Self::FiveColumns,
    ];

    /// Modes offered on the vertical (left/right) side: every column arrangement, no `SingleLine`.
    pub const VERTICAL: [InfoPanelMode; 5] = [
        Self::OneColumn,
        Self::TwoColumns,
        Self::ThreeColumns,
        Self::FourColumns,
        Self::FiveColumns,
    ];

    /// Modes the tray offers for a side: all six horizontal, the five column modes vertical.
    pub fn offered(horizontal: bool) -> &'static [InfoPanelMode] {
        if horizontal {
            &Self::ALL
        } else {
            &Self::VERTICAL
        }
    }

    /// Vertical coercion: `SingleLine` -> `OneColumn`; every other mode unchanged.
    pub fn for_vertical(self) -> Self {
        match self {
            Self::SingleLine => Self::OneColumn,
            mode => mode,
        }
    }

    pub fn as_str(self) -> &'static str {
        match self {
            Self::SingleLine => "single_line",
            Self::OneColumn => "one_column",
            Self::TwoColumns => "two_columns",
            Self::ThreeColumns => "three_columns",
            Self::FourColumns => "four_columns",
            Self::FiveColumns => "five_columns",
        }
    }

    /// Column count 1..=5, or `None` for `SingleLine`.
    pub fn columns(self) -> Option<usize> {
        match self {
            Self::SingleLine => None,
            Self::OneColumn => Some(1),
            Self::TwoColumns => Some(2),
            Self::ThreeColumns => Some(3),
            Self::FourColumns => Some(4),
            Self::FiveColumns => Some(5),
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` value; includes legacy `preview_footer_*`
    /// and `footer_*` spellings from the old `Preview Footer` names (legacy `hover_chrome_bar`
    /// mode values also route here via `src/config/config/ini_mapping.rs::apply_ini`). `None`
    /// for an unknown value.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "single_line"
            | "single-line"
            | "single line"
            | "preview_footer_single_line"
            | "footer_single_line"
            | "line" => Some(Self::SingleLine),
            "one_column"
            | "one-column"
            | "one column"
            | "1_column"
            | "1 column"
            | "preview_footer_one_column"
            | "footer_one_column" => Some(Self::OneColumn),
            "two_columns"
            | "two-columns"
            | "two columns"
            | "2_columns"
            | "preview_footer_two_columns"
            | "footer_two_columns" => Some(Self::TwoColumns),
            "three_columns"
            | "three-columns"
            | "three columns"
            | "3_columns"
            | "preview_footer_three_columns"
            | "footer_three_columns" => Some(Self::ThreeColumns),
            "four_columns"
            | "four-columns"
            | "four columns"
            | "4_columns"
            | "preview_footer_four_columns"
            | "footer_four_columns" => Some(Self::FourColumns),
            "five_columns"
            | "five-columns"
            | "five columns"
            | "5_columns"
            | "preview_footer_five_columns"
            | "footer_five_columns" => Some(Self::FiveColumns),
            _ => None,
        }
    }
}

/// Where a hover preview's `Info Panel` is placed relative to the preview (`Information → Info
/// Panel → Position`). `Best` resolves to the side leaving the preview its base box when
/// possible, else the most pixels (`resolve_info_panel`); the other four name the side outright.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum InfoPanelPosition {
    Best,
    Top,
    Bottom,
    Left,
    Right,
}

impl InfoPanelPosition {
    /// Positions in tray order.
    pub const ALL: [InfoPanelPosition; 5] =
        [Self::Best, Self::Top, Self::Bottom, Self::Left, Self::Right];

    pub fn as_str(self) -> &'static str {
        match self {
            Self::Best => "best",
            Self::Top => "top",
            Self::Bottom => "bottom",
            Self::Left => "left",
            Self::Right => "right",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown position.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "best" | "default" | "auto" => Some(Self::Best),
            "top" | "above" => Some(Self::Top),
            "bottom" | "below" => Some(Self::Bottom),
            "left" => Some(Self::Left),
            "right" => Some(Self::Right),
            _ => None,
        }
    }
}

/// Default `InfoPanelPosition::Best`.
pub const DEFAULT_INFO_PANEL_POSITION: InfoPanelPosition = InfoPanelPosition::Best;

/// Default horizontal (top/bottom) panel layout: `InfoPanelMode::SingleLine`.
pub const DEFAULT_INFO_PANEL_HORIZONTAL: InfoPanelMode = InfoPanelMode::SingleLine;

/// Default vertical (left/right) panel layout: `InfoPanelMode::OneColumn`.
pub const DEFAULT_INFO_PANEL_VERTICAL: InfoPanelMode = InfoPanelMode::OneColumn;

/// Resolved `Info Panel` style: side choice plus horizontal and vertical layouts.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct InfoPanelStyle {
    pub position: InfoPanelPosition,
    pub horizontal: InfoPanelMode,
    pub vertical: InfoPanelMode,
}

impl Default for InfoPanelStyle {
    fn default() -> Self {
        Self {
            position: DEFAULT_INFO_PANEL_POSITION,
            horizontal: DEFAULT_INFO_PANEL_HORIZONTAL,
            vertical: DEFAULT_INFO_PANEL_VERTICAL,
        }
    }
}

/// Default `false`: pinning a hover takes its chrome down. On, a pinned preview keeps the hover
/// `Info Panel` and updates it with the file; requires `hover_chrome_bar == InfoPanel` (the tray
/// `Information → Info Panel → Persist in Pin Mode` row also sets it).
/// XREF: src/ui/preview_window/pin_info.rs::current_pin_info_panel_mode
pub const DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE: bool = false;

/// What a hover preview wears around its file name (`Information`): opaque title bar,
/// translucent bar over the preview, info panel, or nothing (default).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum HoverChromeBar {
    /// Opaque title bar above the preview, no command buttons; `apply_bar_layout` scales the
    /// media to fit the box minus the bar.
    ChromeBar,
    /// Translucent pin-style bar drawn over the top of the preview without shrinking it; opacity
    /// from `hover_chrome_transparency`.
    ChromeBarTransparent,
    /// Info panel beside/around the preview carrying the file name and details
    /// (`InfoPanelStyle`).
    InfoPanel,
    /// No hover chrome (default).
    None,
}

impl HoverChromeBar {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::ChromeBar => "chrome_bar",
            Self::ChromeBarTransparent => "chrome_bar_transparent",
            Self::InfoPanel => "info_panel",
            Self::None => "none",
        }
    }

    pub fn is_info_panel(self) -> bool {
        matches!(self, Self::InfoPanel)
    }

    /// Parse trimmed, case-insensitive `config.ini` value, including legacy `preview_footer`
    /// aliases; `None` for an unknown style.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "chrome_bar" | "chrome bar" | "bar" | "opaque" | "normal" => Some(Self::ChromeBar),
            "chrome_bar_transparent"
            | "chrome bar (transparent)"
            | "chrome bar transparent"
            | "transparent"
            | "translucent" => Some(Self::ChromeBarTransparent),
            "info_panel" | "info panel" | "preview_footer" | "preview footer" => {
                Some(Self::InfoPanel)
            }
            "none" | "off" | "disabled" => Some(Self::None),
            _ => None,
        }
    }
}

/// Default `HoverChromeBar::None`: no hover chrome.
pub const DEFAULT_HOVER_CHROME_BAR: HoverChromeBar = HoverChromeBar::None;

/// Default `25`: transparency of `HoverChromeBar::ChromeBarTransparent`.
/// UNIT: percent `0` solid..=`100` fully see-through; clamped by
/// `sanitize_hover_chrome_transparency`; `100` hides the bar (`hover_chrome::sync`).
pub const DEFAULT_HOVER_CHROME_TRANSPARENCY: u32 = 25;

/// Clamp a hand-edited transparency to `0..=100`.
/// UNIT: percent; `0` solid, `100` fully see-through (bar hidden by `hover_chrome::sync`).
pub fn sanitize_hover_chrome_transparency(value: u32) -> u32 {
    value.min(100)
}

/// What a pinned window's minimize button puts it away as unless the configuration says
/// otherwise (`Pin Mode → Minimize`).
///
/// Both forms collapse the pin (hovers are held back until it is restored or closed) and both
/// honor `pin_pause_video`/`pin_pause_audio` (see `pin_bubble::settle_bubble_playback`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinMinimizeTo {
    /// Round draggable bubble on the desktop where the minimize button was; no taskbar button
    /// normally.
    Bubble,
    /// Hide the window and show the app's taskbar stand-in button named for the pinned file
    /// (`src/ui/preview_window/pin_taskbar.rs`).
    Taskbar,
}

impl PinMinimizeTo {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Bubble => "bubble",
            Self::Taskbar => "taskbar",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown place.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "bubble" | "to bubble" | "balloon" => Some(Self::Bubble),
            "taskbar" | "to taskbar" | "bar" => Some(Self::Taskbar),
            _ => None,
        }
    }
}

/// Default `PinMinimizeTo::Bubble`: round desktop bubble; no taskbar button normally.
pub const DEFAULT_PIN_MINIMIZE_TO: PinMinimizeTo = PinMinimizeTo::Bubble;

/// What a pin keeps of its size when it switches files (`Pin Mode → Scaling`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinScalingMode {
    /// Keep the pin's current size bound (if any) across swaps.
    UntilResized,
    /// Drop the bound and re-fit each file from its kind's scaling setting.
    UseScalingSettings,
}

impl PinScalingMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::UntilResized => "until_resized",
            Self::UseScalingSettings => "use_scaling_settings",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown mode.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "until_resized" | "until resized" | "keep" => Some(Self::UntilResized),
            "use_scaling_settings" | "use scaling settings" | "scaling" => {
                Some(Self::UseScalingSettings)
            }
            _ => None,
        }
    }
}

/// Default `PinScalingMode::UntilResized`.
pub const DEFAULT_PIN_SCALING_MODE: PinScalingMode = PinScalingMode::UntilResized;

/// What a pinned window does when it loses focus or a press lands outside it (`Pin Mode → Out of
/// Focus`).
///
/// `Close` fires on focus loss after having held focus (`a_pin_lost_the_focus`) or on an outside
/// press (`a_press_elsewhere_closes_the_pin`), including a click in Explorer. GOTCHA: collapsed
/// bubbles and detached windows are never closed; an always-on-top pin closes only when
/// `pin_out_of_focus_affect_always_on_top` is on
/// (`src/ui/preview_window/pin_lifecycle.rs::a_pin_may_close_out_of_focus`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinOutOfFocus {
    /// Leave the pin up when it loses focus.
    Nothing,
    /// Close the pin on focus loss or an outside press.
    Close,
}

impl PinOutOfFocus {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Nothing => "nothing",
            Self::Close => "close",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` spelling; `None` for an unknown answer.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "nothing" | "none" | "off" | "leave" => Some(Self::Nothing),
            "close" | "close pin" | "close on blur" => Some(Self::Close),
            _ => None,
        }
    }
}

/// Default `PinOutOfFocus::Nothing`: pins stay standing until closed by hand.
pub const DEFAULT_PIN_OUT_OF_FOCUS: PinOutOfFocus = PinOutOfFocus::Nothing;

/// Default `false`: `Out of Focus → Close` leaves always-on-top pins standing; on, it closes them
/// too (`Pin Mode → Out of Focus → Affect Always On Top`). The tray row is greyed unless `Close`
/// is selected.
pub const DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP: bool = false;

/// What this run may show at all: the first gate, ahead of `preview_enabled`/`pin_enabled`
/// (`AppConfig::hover_gate_allows`, `AppConfig::pin_gate_allows`). Tray: `Preview Mode` (below
/// `Pin Mode`); the toggle key flips the selected gate after this mode (`ToggleKeyTarget`).
///
/// `Both` (default): hovers and pins. `HoverPromotion`: hovers, and pins only by promoting a
/// live (settled or owed) hover — no cold press (`allows_cold_pin`). `HoverOnly`: hovers only.
/// `PinOnly`: cold pins only, no hovers.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PreviewMode {
    Both,
    HoverPromotion,
    HoverOnly,
    PinOnly,
}

impl PreviewMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Both => "both",
            Self::HoverPromotion => "hover_promotion",
            Self::HoverOnly => "hover_only",
            Self::PinOnly => "pin_only",
        }
    }

    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "both" | "both_mode" => Some(Self::Both),
            "hover_promotion"
            | "hover_plus_promotion"
            | "hover_preview_promotion"
            | "hover_preview_plus_promotion"
            | "hover promotion"
            | "hover preview + promotion" => Some(Self::HoverPromotion),
            "hover_only" | "hover_preview_only" | "hover only" | "hover preview only" | "hover" => {
                Some(Self::HoverOnly)
            }
            "pin_only" | "pin_mode_only" | "pin only" | "pin mode only" | "pin" => {
                Some(Self::PinOnly)
            }
            _ => None,
        }
    }

    /// Whether this mode allows raising a hover (gates apply afterwards).
    pub fn allows_hover(self) -> bool {
        matches!(self, Self::Both | Self::HoverOnly | Self::HoverPromotion)
    }

    /// Whether this mode allows taking up a pin (gates apply afterwards). `HoverPromotion`
    /// still allows promoting a live hover; it refuses only a cold pin (see `allows_cold_pin`).
    pub fn allows_pin(self) -> bool {
        matches!(self, Self::Both | Self::PinOnly | Self::HoverPromotion)
    }

    /// Whether the pin key may raise a pin with no hover on screen (cold press): true for
    /// `Both` and `PinOnly`, false for `HoverPromotion` and `HoverOnly`.
    pub fn allows_cold_pin(self) -> bool {
        matches!(self, Self::Both | Self::PinOnly)
    }
}

/// Default `PreviewMode::Both`.
pub const DEFAULT_PREVIEW_MODE: PreviewMode = PreviewMode::Both;

/// What the toggle key flips under the active mode (`Preview Mode → Toggle Key`).
///
/// A gate after `PreviewMode`, not a mode: in `Both`, flips both gates (`Both`),
/// `preview_enabled` (`HoverOnly`) or `pin_enabled` (`PinOnly`). Outside `Both`,
/// `AppConfig::toggle_key_target_in_effect` forces the one standing gate (hover in `HoverOnly`
/// and `HoverPromotion`, pin in `PinOnly`) and the tray submenu is greyed.
/// XREF: src/shell/tray/commands/toggles.rs::toggle_by_the_toggle_key
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ToggleKeyTarget {
    Both,
    HoverOnly,
    PinOnly,
}

impl ToggleKeyTarget {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Both => "both",
            Self::HoverOnly => "hover_only",
            Self::PinOnly => "pin_only",
        }
    }

    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "both" | "both_modes" | "toggle_both" => Some(Self::Both),
            "hover_only"
            | "hover_preview_only"
            | "hover only"
            | "hover preview only"
            | "hover"
            | "toggle_hover_preview_only" => Some(Self::HoverOnly),
            "pin_only"
            | "pin_mode_only"
            | "pin only"
            | "pin mode only"
            | "pin"
            | "toggle_pin_mode_only"
            | "toggle_only_pin_mode" => Some(Self::PinOnly),
            _ => None,
        }
    }
}

/// Default target in `Both`: `ToggleKeyTarget::HoverOnly`.
pub const DEFAULT_TOGGLE_KEY_TARGET: ToggleKeyTarget = ToggleKeyTarget::HoverOnly;

/// What a *pinned* playing file does at the end of its pass.
///
/// `Pause`: stop and hold the card — a film rewinds to its first frame and pauses, a sound
/// stops with the card at 0 and a play button. `Loop`: replay the same file. `Continue` (tray
/// label `Jump`): ask the pin's walk for its next file, the same ask as Next — filtered by the
/// anchor's `PinNavFileTypes` and the pin's shuffle (shuffled pool is only the anchor's own
/// list kind; `src/ui/preview_window/pin_walk.rs`).
///
/// End of pass only: `Next`/`Previous` and caption buttons use the walk directly and never read
/// this setting (`pin_walk::step_to`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinEndOfFile {
    /// Hold at the start: film rewound to first frame; sound stopped with card at 0 and play
    /// button.
    Pause,
    /// Replay the same file from the start.
    Loop,
    /// Ask the walk for its next file (tray label `Jump`).
    Continue,
}

impl PinEndOfFile {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Pause => "pause",
            Self::Loop => "loop",
            Self::Continue => "continue",
        }
    }

    /// Parse trimmed, case-insensitive `config.ini` value; `next`/`to next` aliases read as
    /// `Continue`; `None` for an unknown value. Legacy `pin_mode_*_jump=shuffle|random` ->
    /// `Continue` + shuffle is handled in `src/config/config/ini_mapping.rs::retired_end_of_file`.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "pause" | "paused" | "stop" | "hold" => Some(Self::Pause),
            "loop" => Some(Self::Loop),
            "continue" | "next" | "to_next" | "to next" | "tonext" => Some(Self::Continue),
            _ => None,
        }
    }
}

/// Default for pinned films: `PinEndOfFile::Loop` (replay). Tray: `Preview Settings → Video →
/// Pin Mode → End of File`.
pub const DEFAULT_PIN_MODE_VIDEO_END_OF_FILE: PinEndOfFile = PinEndOfFile::Loop;
/// Default for pinned sounds: `PinEndOfFile::Loop` (replay). Tray: `Preview Settings → Audio →
/// Pin Mode → End of File`.
pub const DEFAULT_PIN_MODE_AUDIO_END_OF_FILE: PinEndOfFile = PinEndOfFile::Loop;
/// Default `false`: pinned film walk uses folder order. On, next/previous step through one
/// shuffled permutation of the folder's video files (`lists::VIDEO.claims`), each visited once
/// before a reshuffle (`pin_walk`). Tray: `Preview Settings → Video → Pin Mode → Shuffle`.
pub const DEFAULT_PIN_MODE_VIDEO_SHUFFLE: bool = false;
/// Default `false`: pinned sound walk uses folder order. On, next/previous step through one
/// shuffled permutation of the folder's audio files (`lists::AUDIO.claims`), each visited once
/// before a reshuffle (`pin_walk`). Tray: `Preview Settings → Audio → Pin Mode → Shuffle`.
pub const DEFAULT_PIN_MODE_AUDIO_SHUFFLE: bool = false;
/// Default `true`: a pinned sound's playlist band scrolls to the row the walk stepped onto
/// (`Next`, `Previous`, end-of-file `Continue`); hand/listing picks do not move it. Off: no camera
/// centring; the band still minimally scrolls the row into view (`keep_the_selection_in_sight`;
/// `src/ui/preview_window/pin_playlist.rs::the_camera_follows_a_seek`).
/// Tray: `Preview Settings → Audio → Pin Mode → Playlist → Camera Follows on Seek`.
pub const DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS: bool = true;
/// Default `false`: a sound taken up pinned leaves the playlist band as the previous pin left
/// it. On, a sound pin opens with the band under it only if no band is already open and the pin
/// shows a sound card (`src/ui/preview_window/pin_playlist.rs::open_for_the_card`). Tray:
/// `Preview Settings → Audio → Pin Mode → Playlist → Always Open Playlist`.
pub const DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN: bool = false;
/// Default `false`: pinned picture walk uses folder order. On, next/previous step through one
/// shuffled permutation of the folder's image files (`lists::IMAGE.claims`) like video/audio.
/// Tray: `Preview Settings → Image → Pin Mode → Shuffle`.
pub const DEFAULT_PIN_MODE_IMAGE_SHUFFLE: bool = false;
/// Default `true`: a hovered film loops (`video_loop`); off, it plays once and stops at the end.
/// Pinned loops use `pin_mode_video_end_of_file`.
pub const DEFAULT_VIDEO_LOOP: bool = true;
/// Default `true`: a hovered sound loops (`audio_loop`); off, it plays once and stops. Pinned
/// loops use `pin_mode_audio_end_of_file`.
pub const DEFAULT_AUDIO_LOOP: bool = true;

#[cfg(test)]
mod tests {
    use super::*;

    /// The four engines in this list round-trip through `config.ini` spellings
    /// (`as_str`/`from_str`); `GridCraft`, `DeckCraft` and `ArtCraft` are not covered here.
    #[test]
    fn an_engine_round_trips_through_its_name() {
        for engine in [
            OfficeEngine::MicrosoftOffice,
            OfficeEngine::LibreOffice,
            OfficeEngine::OnlyOffice,
            OfficeEngine::WordCraft,
        ] {
            assert_eq!(OfficeEngine::from_str(engine.as_str()), Some(engine));
        }
    }

    /// Every `OfficeFallback` variant round-trips, including `Best` (the walk that names no one
    /// engine) and `ArtCraft`.
    #[test]
    fn a_fallback_round_trips_through_its_name() {
        for fallback in [
            OfficeFallback::Best,
            OfficeFallback::MicrosoftOffice,
            OfficeFallback::LibreOffice,
            OfficeFallback::OnlyOffice,
            OfficeFallback::ArtCraft,
        ] {
            assert_eq!(OfficeFallback::from_str(fallback.as_str()), Some(fallback));
        }
        // Legacy `wordcraft` reads as `ArtCraft` (`OfficeFallback::from_str`): a file written
        // before the trio conversion falls back to the member for the document's family rather
        // than WordCraft alone for every family.
        assert_eq!(
            OfficeFallback::from_str("wordcraft"),
            Some(OfficeFallback::ArtCraft)
        );
    }
}
