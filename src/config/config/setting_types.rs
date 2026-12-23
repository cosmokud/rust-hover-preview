//! The shapes a setting's value can take, and the word each one is written as in
//! `config.ini`. Every enum here carries its own spelling both ways, so a setting of this
//! kind is written and read without the file's shape knowing anything about it.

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

/// How the preview is sized relative to the media's native pixel dimensions.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PreviewScale {
    /// Scale as large as the available display area allows.
    FitToScreen,
    /// Scale as large as the available display area allows, then reduced to this
    /// share of it.
    ///
    /// A source that is drawn at any size it is asked for — a PDF page, an SVG
    /// document, a page Office rendered — is laid out at fit-to-screen, because the
    /// display's room is free quality there, and a configured percentage below `100`
    /// is answered by reducing that size rather than ignored. A bitmap's settings
    /// hold the same shares, where the fitted size is the bitmap's own rather than
    /// the room's (see `bitmap_at_display_scale`), which is why this is a value the
    /// configuration keeps and writes back as the share it names.
    FitToScreenReduced(u32),
    /// Scale by a percentage of the media's native size.
    Percent(u32),
}

impl PreviewScale {
    pub fn as_str(self) -> String {
        match self {
            Self::FitToScreen => "fit".to_string(),
            // The reduced fit is a scale the bitmap settings hold, and what a
            // file would be read back as is the share it asks for.
            Self::FitToScreenReduced(percent) => format!("screen {percent}"),
            Self::Percent(percent) => sanitize_preview_scale_percent(percent).to_string(),
        }
    }

    /// Requested scale relative to the native size, or `None` when the preview
    /// should use the largest scale the display area allows.
    pub fn target_scale(self) -> Option<f32> {
        match self {
            Self::FitToScreen | Self::FitToScreenReduced(_) => None,
            Self::Percent(percent) => Some(sanitize_preview_scale_percent(percent) as f32 / 100.0),
        }
    }

    /// The share of the fitted size this scale asks for: `1.0` where the preview
    /// takes the room it is given, less where it is a reduction of that room.
    pub fn fit_share(self) -> f32 {
        match self {
            Self::FitToScreenReduced(percent) => {
                sanitize_preview_scale_percent(percent) as f32 / 100.0
            }
            _ => 1.0,
        }
    }

    /// The scale a `config.ini` value names, or `None` for one that is neither a
    /// percentage nor a word for the fit.
    pub(crate) fn from_str(value: &str) -> Option<Self> {
        Self::from_str_with(value, sanitize_preview_scale_percent)
    }

    /// The scale a sound's `config.ini` value names, or `None` for one that is
    /// neither a percentage nor a word for the fit.
    ///
    /// The same words as a picture's scale are read, through the sound's own
    /// bounds rather than the picture's: the setting is a share of the display
    /// rather than of the file, so a hand-edited percentage past the whole
    /// display is the whole display, and a `0` — a share of nothing — is the
    /// share a fresh installation starts at. A value that names nothing is
    /// `None`, which leaves the setting where the configuration already holds
    /// it rather than guessing.
    pub(crate) fn from_audio_str(value: &str) -> Option<Self> {
        Self::from_str_with(value, sanitize_audio_scale_percent)
    }

    /// The words and the number every scale reads a `config.ini` value as:
    /// the fit words name the whole room, and a percentage is read through
    /// the bounds the caller's own setting holds, which is the one difference
    /// between a picture's scale and a sound's — the cascade that turns a
    /// written value into one of them is the same either way.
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

    /// The reduced fit a `config.ini` value names: the share the fit is
    /// reduced to, written around the word for the room it is a share of.
    /// The words are as lenient as the fit's own are, and the share is
    /// read through the bounds the caller's setting holds, which is the one
    /// difference a picture's scale and a sound's have — the cascade that
    /// turns a written value into one of them is the same either way.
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

/// What a PDF page — the `Ebook` kind — is drawn at unless the configuration says
/// otherwise: the whole of the room the display has for it, which is the answer that asks
/// for nothing in particular — the page at its own size where the display can hold it,
/// reduced only where it cannot.
pub const DEFAULT_EBOOK_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// The same for a page of the `Document` kind, drawn by the application that owns the
/// format or by the render engine beside it.
pub const DEFAULT_DOCUMENT_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// What a picture, a video and an animated picture are drawn at unless the configuration
/// says otherwise: the size each file asks for, at the share its own setting names.
pub const DEFAULT_PREVIEW_SCALE: PreviewScale =
    PreviewScale::Percent(DEFAULT_PREVIEW_SCALE_PERCENT);
pub const DEFAULT_VIDEO_SCALE: PreviewScale = PreviewScale::Percent(DEFAULT_VIDEO_SCALE_PERCENT);
pub const DEFAULT_ANIMATED_SCALE: PreviewScale =
    PreviewScale::Percent(DEFAULT_ANIMATED_SCALE_PERCENT);
/// What a sound's card is drawn at unless the configuration says otherwise: a
/// share of the room the display has for it, at the tenth the card was measured
/// at across the files it was tried on. A card holds no bitmap of the file's own
/// to take a share of — what it holds is laid out over the room the setting
/// names, its height kept by the font it is set in — so the room is the whole
/// question, as it is for the drawings and documents beside it.
pub const DEFAULT_AUDIO_SCALE: PreviewScale = PreviewScale::Percent(DEFAULT_AUDIO_SCALE_PERCENT);
/// The same for a vector drawing, at the whole of the room: a drawing is drawn at whatever
/// size it is asked for — an SVG document by the browser that rasterizes nothing until it
/// is told the size, a metafile by the drawing layer playing its records again — so the
/// room the display has is free quality rather than an enlargement, and the size that asks
/// for nothing in particular is all of it. A share below it is a size the user picked, and
/// reduces what the room would have given rather than being ignored.
pub const DEFAULT_VECTOR_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// The same for a design document, at the whole of the room: what a preview of one is made
/// of is the picture the file keeps of the whole document, so the question the setting
/// answers is how much of the display to give it, and the answer that asks for nothing in
/// particular is the room the display has.
pub const DEFAULT_DESIGN_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// The same for a model, at the whole of the room: a scene has no size of its own — the
/// picture f3d draws of one is drawn at whatever box it is asked for — so the question the
/// setting answers is how much of the display to give that box, and the answer that asks for
/// nothing in particular is all of it, the way it is for a page or a drawing.
pub const DEFAULT_MODEL_SCALE: PreviewScale = PreviewScale::FitToScreen;
/// The same for a font specimen, at the share rather than the whole of the room: a specimen
/// is a page of text rather than a document to be studied, and half the display holds the
/// pangram at a size that can be read at a glance.
pub const DEFAULT_FONT_SCALE: PreviewScale = PreviewScale::Percent(DEFAULT_FONT_SCALE_PERCENT);
/// The share of the display a text page is given before it is measured: the whole of it, like
/// the drawing, the document and the page beside it. A text page has no size of its own to take
/// a share of, so the setting is the room it may be measured in.
pub const DEFAULT_TEXT_SCALE: PreviewScale = PreviewScale::FitToScreen;

/// Which engine an Office document's page is asked of, as the tray's
/// `Engine → Office Engine` lists it.
///
/// There are four choices to ask, and the choice between them is one setting: the application
/// that owns the format, which is what a page of one has always been drawn by; the render
/// engine beside it — an installed LibreOffice — which draws every Office document whether the
/// application is here or not; ONLYOFFICE's Document Builder; and the ArtCraft trio as one
/// choice, which resolves to its word-processing, spreadsheet or presentation converter by the
/// document's family (`wordcraft-cli.exe`, `gridcraft-cli.exe`, `deckcraft-cli.exe`). What the
/// last three are for is a machine where the application draws a page badly or not at all, or
/// one whose user would rather every document of the kind came out of the engine they know
/// (see `office_formats::page_engine`). The trio's members are engines in their own right —
/// a page is always keyed by the member that drew it — where `ArtCraft` itself is only a
/// choice and is never asked to draw anything.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeEngine {
    /// Word, Excel or PowerPoint, and the render engine as the fallback for a family this
    /// machine has no application for.
    MicrosoftOffice,
    /// The render engine for every Office document, where one is installed to be asked.
    LibreOffice,
    /// ONLYOFFICE's Document Builder, which converts a document to a page through its own
    /// `docbuilder.exe` (see `cli_office_render`).
    OnlyOffice,
    /// WordCraft's command-line converter, which writes a page with `wordcraft-cli.exe`
    /// (see `cli_office_render`).
    WordCraft,
    /// GridCraft's command-line converter, which writes a workbook's page with
    /// `gridcraft-cli.exe` (see `cli_office_render`).
    GridCraft,
    /// DeckCraft's command-line converter, which writes a presentation's page with
    /// `deckcraft-cli.exe` (see `cli_office_render`).
    DeckCraft,
    /// The ArtCraft trio as one choice: the member for the document's family is asked
    /// instead (see `office_formats::for_document`), so this name is a choice the tray
    /// makes and never an engine a page is keyed by.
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

    /// Whether this engine is one of the command-line converters rather than an application
    /// driven through its own interface. The two share a pipeline and differ only in the
    /// program asked and the arguments it is given.
    pub fn is_cli(self) -> bool {
        matches!(
            self,
            Self::OnlyOffice | Self::WordCraft | Self::GridCraft | Self::DeckCraft
        )
    }

    /// Whether a hover of this engine's is a ranged first page — the first slide, sheet or
    /// page — with the whole document converted apart for a pin (see
    /// `document_cache::whole_engine`).
    ///
    /// LibreOffice and the ArtCraft trio can each be asked for one page; ONLYOFFICE's
    /// Document Builder has no page selection to ask for, so its one conversion is both.
    /// Microsoft Office exports one page for a hover and the whole document on pin demand
    /// under the same `-full` name for every family (see `office_render`): its hover is not a
    /// ranged CLI/LO conversion, so it is not listed here. `ArtCraft` is a choice rather than
    /// an engine: neither is ranged.
    pub(crate) fn ranges_hover(self) -> bool {
        matches!(
            self,
            Self::LibreOffice | Self::WordCraft | Self::GridCraft | Self::DeckCraft
        )
    }

    /// The engine a `config.ini` value names, or `None` for one that is neither: a value the
    /// app cannot read leaves the setting where it is, and the file is written back with the
    /// value the app is actually using (see `differs`).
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

/// Which engine is asked when the chosen Office engine cannot read a document, as the tray's
/// `Engine → Office Engine → Fallback` lists it.
///
/// `Best` is the machine's own answer: Microsoft Office first, then LibreOffice, then
/// ONLYOFFICE and the ArtCraft trio's members, each skipped where it is not installed. The
/// others name one engine plainly — `ArtCraft` being the trio as one choice, expanded to
/// the member for the document's family wherever it stands in the chain, exactly as it is
/// when the trio is the chosen engine (see `office_formats::for_document`). The fallback
/// is only reached for a document the engine in front of it does not read at all (see
/// `office_formats::for_document`), not for one it reads and then fails on.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeFallback {
    /// The first engine this machine has, in the order the app prefers them.
    Best,
    MicrosoftOffice,
    LibreOffice,
    OnlyOffice,
    /// The ArtCraft trio as one fallback choice: the member for the document's family is
    /// asked instead (see `office_formats::for_document`), so a workbook falls back to
    /// GridCraft and a presentation to DeckCraft, not only a word-processing document to
    /// WordCraft as the fallback this replaces did.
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
            // A member's name alone is the trio choice now, as an old `wordcraft` value
            // is read for `office_engine`: the fallback this replaces named WordCraft
            // alone, so a workbook or a deck falling back found no engine at all.
            "artcraft" | "art craft" | "wordcraft" | "word craft" | "gridcraft" | "grid craft"
            | "deckcraft" | "deck craft" => Some(Self::ArtCraft),
            _ => None,
        }
    }
}

/// Which engine plays a video, as the tray's `Engine -> Select Engine -> Video` lists it.
///
/// `Best` is the machine's own answer and the default: mpv wherever it is installed, and
/// otherwise `Hybrid` where FFmpeg is and `Native` where it is not (see
/// `video_hw::resolve_video_engine`). The other four name one engine each — mpv, a player of its
/// own; the media engine Windows has; FFmpeg's `ffplay` — or, `Hybrid`, a rule between two of
/// them, whatever the machine would have preferred.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum VideoEngine {
    /// The best engine this machine has for the file.
    Best,
    /// mpv, in a window of its own: a player of its own rather than a part of FFmpeg's, preferred
    /// to both of the others wherever it is installed.
    Mpv,
    /// The media engine Windows has, drawn into this window's own frame.
    Native,
    /// FFmpeg's `ffplay`, in a window of its own.
    Ffmpeg,
    /// The media engine for a film small enough to draw here and FFmpeg's player for a larger one:
    /// drawing a big film through this window costs more than handing it to a player, and drawing
    /// a small one costs less. What divides the two is `VIDEO_FFMPEG_ABOVE_PIXELS` total pixels,
    /// and a film nobody measured is handed over as well, because it is the probe that would have
    /// weighed it that could not read it (see `video_hw::resolve_video_engine`).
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

    /// Whether this machine has the engine this choice names, which is what a tray row is greyed on
    /// and what a choice is put back to `Best` for at a start. `Best` is always here — it is the
    /// app's own answer rather than a named player — and `Native` is the engine Windows ships;
    /// `Ffmpeg` and `Hybrid` need `ffplay`, and `Mpv` needs `mpv` (see
    /// `video_hw::resolve_video_engine`).
    pub(crate) fn installed(self) -> bool {
        match self {
            Self::Best | Self::Native => true,
            Self::Ffmpeg | Self::Hybrid => codecs::ffplay_available(),
            Self::Mpv => codecs::mpv_available(),
        }
    }

    /// Whether this machine has the engine this choice names under `config` — the picked
    /// `mpv.exe` or FFmpeg folder where one is set, the detected installations otherwise —
    /// asked of the configuration in hand rather than of the lock behind it, for the reason
    /// `OfficeEngine::installed_in` is: a caller holding the configuration (the walk that
    /// puts an unavailable choice back at a reload) would deadlock on [`installed`].
    pub(crate) fn installed_in(self, config: &AppConfig) -> bool {
        match self {
            Self::Best | Self::Native => true,
            Self::Ffmpeg | Self::Hybrid => codecs::ffplay_available_in(config),
            Self::Mpv => codecs::mpv_available_in(config),
        }
    }

    /// The engine a `config.ini` value names, or `None` for one that names no player: a value
    /// the app cannot read leaves the setting where it is (see `OfficeEngine::from_str`).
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

/// How long an engine that is kept warm between documents is kept.
///
/// Three settings are one shape: the Office engines — Microsoft Office and LibreOffice,
/// kept under the one `office_engine_idle` — the WebView2 engine that draws SVG documents,
/// which is a browser process, and mpv. Each is kept for a while after the last document
/// and then let go, each may be kept for the life of the app, and each takes the same words
/// in `config.ini`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum EngineIdle {
    /// Kept while the user is at the keyboard, and let go once the run has gone
    /// `afk_timer_seconds` without hover, preview or pin activity: what an older build said with
    /// its `Persistent` toggle off and its TTL ignored, said in one list rather than two controls
    /// (see `app::afk`).
    Away,
    /// Kept for this many seconds after the family's last page, `0` included: an
    /// engine let go as soon as it has drawn one.
    Seconds(u64),
    /// Kept for as long as the app runs.
    ///
    /// An engine that is never let go is never left holding what a render did to
    /// it either. The automation settings a render needs are taken and put back
    /// around each render rather than held for the engine's life (see
    /// `office_render`), so what an indefinite setting keeps is a process that is
    /// doing nothing this app's business — which is what makes it safe to keep an
    /// instance that is the user's own Word or Excel.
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

    /// Whether an engine that has gone `idle_for` without drawing a page has been
    /// idle long enough to be let go.
    ///
    /// `Away` is the one value an idle time does not answer: what bounds that engine is the
    /// away timer, the time since the run's last hover, preview or pin activity, which every
    /// process reads from the run's own facts (see `app::afk`). An engine that is kept for the
    /// life of the app never has.
    pub fn has_expired(self, idle_for: Duration) -> bool {
        match self {
            Self::Away => crate::app::afk::the_run_is_away(),
            Self::Seconds(seconds) => idle_for >= Duration::from_secs(seconds),
            Self::Indefinite => false,
        }
    }
}

fn sanitize_engine_idle_secs(seconds: u64) -> u64 {
    seconds.min(MAX_OFFICE_ENGINE_IDLE_SECS)
}

/// The away time a hand-edited `afk_timer_seconds` is read through, so that a number past
/// what the menu offers is brought to the ceiling rather than taken as it is. `0` is left
/// alone: the menu does not offer it either, and an engine let go the moment the activity
/// clock starts is a setting someone may mean.
pub(super) fn sanitize_afk_timer_secs(seconds: u64) -> u64 {
    seconds.min(MAX_AFK_TIMER_SECS)
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TransparentBackground {
    Transparent,
    Black,
    White,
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

/// What a picture is drawn over unless the configuration says otherwise — and with it
/// every other preview this app draws rather than one a page is handed to it: a PDF page,
/// a painted text frame, a page Office rendered, a design document's own picture.
///
/// A checkerboard, which is how transparency is shown wherever it is shown at all: what a
/// picture's alpha channel leaves unpainted is the pixels under the picture, and the
/// squares are the answer that cannot be taken for part of the picture the way black can.
pub const DEFAULT_IMAGE_BACKGROUND: TransparentBackground = TransparentBackground::Checkerboard;

/// What the band beside a zoomed picture is filled with: black, the page that band starts
/// at.
///
/// The band is what a picture a hand has carried off its window leaves behind it, and it is
/// a page rather than a hole: the window it is filled in is layered and hit-tested by the
/// shape of its pixels, so a band left transparent is a band the hand clicks through to
/// whatever stands under the window. Black is where the setting starts because the band is
/// the frame around a picture rather than a page to read one against — the squares a picture
/// is normally drawn over are how a file's alpha is shown, which is the file's question and
/// not this band's (see `zoom_background`).
pub const DEFAULT_ZOOM_BACKGROUND: TransparentBackground = TransparentBackground::Black;

/// The same for a vector drawing — an SVG document the browser draws, or a metafile the
/// drawing layer replays.
///
/// The squares again, and for the reason above with a document's own twist: a drawing
/// says nothing about the sheet under it, and the page a browser is handed can only be
/// given a colour (see `webview_preview::frame_page`), so a backdrop that reads as
/// *nothing here* is the one that keeps an unpainted region from looking painted black.
pub const DEFAULT_VECTOR_BACKGROUND: TransparentBackground = TransparentBackground::Checkerboard;

/// What a font specimen is drawn over: white, which is the page a specimen is written on
/// rather than a backdrop behind one.
///
/// A specimen is this app's own page with a font's glyphs on it, and the ink is picked for
/// the page it is written on — light on black, dark on white and on the squares (see
/// `webview_preview::font_page`) — so what is behind the text is a page's colour rather
/// than a transparency to be shown.
pub const DEFAULT_FONT_BACKGROUND: TransparentBackground = TransparentBackground::White;

/// What a `.dds` texture is drawn over: white.
///
/// The two backdrops that show what stands behind a preview are not offered for a texture
/// at all, and this is where the setting starts instead: a texture's alpha channel is as
/// often a mask, a height or a roughness as it is transparency (see `dds_image`), so what
/// is drawn behind one is a page to read the channels against rather than a hole to look
/// through.
pub const DEFAULT_DDS_BACKGROUND: TransparentBackground = TransparentBackground::White;

/// What a design document is drawn over: the squares, for the reason a picture's is —
/// what a document is previewed from is the picture the file keeps of the whole thing, and
/// that picture's transparency is the document's own.
pub const DEFAULT_DESIGN_BACKGROUND: TransparentBackground = TransparentBackground::Checkerboard;

/// What a page of HTML is drawn over: white, which is the page a page is written on rather
/// than a backdrop behind one.
///
/// A document the browser is handed is a page already — it brings its own markup, its own
/// stylesheet and its own idea of what a heading looks like — so what is behind it is
/// something to read it against, and white is where the setting starts. The two backdrops
/// that show what stands behind a preview are the two a page has no use for, so rather than
/// offering transparency the menu offers the page black, the page white and the squares the
/// picture half keeps.
pub const DEFAULT_HTML_BACKGROUND: TransparentBackground = TransparentBackground::White;

/// The backdrop a texture is drawn over, as the setting keeps it: either of the two a
/// texture is offered, and the default for anything else — a `transparent` or a
/// `checkerboard` a file still holds from when the texture's half of the `Background`
/// submenu listed the same four backdrops as every other half.
pub fn sanitize_dds_background(background: TransparentBackground) -> TransparentBackground {
    match background {
        TransparentBackground::Black | TransparentBackground::White => background,
        TransparentBackground::Transparent | TransparentBackground::Checkerboard => {
            DEFAULT_DDS_BACKGROUND
        }
    }
}

/// The backdrop a page is drawn over, as the setting keeps it: the two pages a preview can
/// be read against and the squares beside them, and the default for the one that is not
/// offered — a `transparent` a hand-edited `config.ini` still holds from when a page was
/// drawn over the vector half's setting, and which is not something a page is offered.
pub fn sanitize_html_background(background: TransparentBackground) -> TransparentBackground {
    match background {
        TransparentBackground::Black
        | TransparentBackground::White
        | TransparentBackground::Checkerboard => background,
        TransparentBackground::Transparent => DEFAULT_HTML_BACKGROUND,
    }
}

/// The backdrop the band beside a zoomed picture is filled with, as the setting keeps it:
/// the three backdrops a band can be filled with, and the default for the one that is not
/// offered — a `transparent` a hand-edited `config.ini` names, which is not something the
/// menu beside it has an item for because what fills a band beside a picture is never a
/// hole in the desktop (see `ZOOM_BACKGROUND_CHOICES`).
pub fn sanitize_zoom_background(background: TransparentBackground) -> TransparentBackground {
    match background {
        TransparentBackground::Black
        | TransparentBackground::White
        | TransparentBackground::Checkerboard => background,
        TransparentBackground::Transparent => DEFAULT_ZOOM_BACKGROUND,
    }
}

/// The marker a theme from the `theme` folder is written after in `config.ini`.
///
/// It is what keeps a file named after a bundled theme apart from the bundled
/// theme of that name: `light.tmTheme` in the folder is `custom:light`, while
/// `light` on its own is Atom One Light however many files the folder holds.
const CUSTOM_THEME_PREFIX: &str = "custom:";

/// Names already interned for [`TextTheme::custom`], so one file name is one
/// `&'static str` however many times a menu or a configuration read hands it over.
static CUSTOM_THEME_NAMES: Lazy<Mutex<HashSet<&'static str>>> =
    Lazy::new(|| Mutex::new(HashSet::new()));

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum TextTheme {
    /// Atom One Light.
    Light,
    /// One Dark Pro.
    Dark,
    /// A `.tmTheme` file in the `theme` folder, by the name it is listed under.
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

    /// The theme a file of that name in the `theme` folder is, interned so that it
    /// can live in a value the rest of the app copies around.
    ///
    /// The folder is listed and `config.ini` is read back whenever either changes,
    /// and both hand a name over again each time; interning is what keeps the same
    /// theme one value rather than a fresh string per reading.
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

    /// The theme a `config.ini` value names, if this machine has one.
    ///
    /// Three spellings, in the order they are read: a name the tray wrote for a
    /// file (`custom:atom-one-light`), the name of a bundled theme — `light`,
    /// `dark`, and the long spellings accepted as ever — and a file in the `theme`
    /// folder written by hand without the marker, its extension optional. A value
    /// that is none of those leaves the theme as it was, which is what puts the
    /// default back when a selection stops making sense.
    pub(super) fn resolve(value: &str) -> Option<Self> {
        let value = value.trim();

        if let Some(name) = value.strip_prefix(CUSTOM_THEME_PREFIX) {
            let name = name.trim();
            if name.is_empty() {
                return None;
            }

            // A file the folder holds under another spelling is still that file,
            // and the menu lists the spelling the folder uses; a name it does not
            // hold is kept as written, so the choice survives a file that is
            // missing for the moment.
            let name = theme_files::find(name).unwrap_or_else(|| name.to_string());
            return Some(Self::custom(&name));
        }

        if let Some(built_in) = Self::from_str(value) {
            return Some(built_in);
        }

        theme_files::find(value).map(|name| Self::custom(&name))
    }
}

/// How a Markdown file is laid out: the document it describes, or the markup
/// itself with the Markdown syntax highlighted like any other source file.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum MarkdownMode {
    Rendered,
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

/// A kind of preview, as the tray's `Preview Types` submenu lists them.
///
/// A gate is not a file list: it says whether previews of that kind may be shown
/// at all, and the lists that decide *which* files of that kind are previewed are
/// left untouched by it, so switching a kind off and back on restores exactly
/// what was configured.
///
/// The last four kinds are not rows of that submenu, because what they name is a rendering
/// path rather than something a user asks for: a document an installed engine draws, a
/// picture an installed converter develops, an archive an installed listing engine reads, and a
/// book an installed ebook engine converts. Each is the same preview as the kind it belongs to — a
/// page, a picture, a page of contents, a book — and is switched by that kind's gate.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PreviewType {
    Images,
    Videos,
    /// Sound files: what this app plays rather than draws, previewed as a card of what the
    /// file holds with the sound behind it — played by the media engine Windows has where its
    /// decoders reach the format and by FFmpeg's player where they do not, both of which are
    /// the machine's answer rather than the user's. See `audio_formats` for what is listed,
    /// `audio_track` for the probe, and `audio_preview` for the card.
    Audio,
    Text,
    /// PDF pages: the one kind this app draws as a page with a reader of its own rather than
    /// by handing the file to an engine, a decoder or the drawing layer. See `pdf_preview`.
    Ebook,
    Archives,
    /// Documents previewed as a page — the words of an Office document, and the drawings and
    /// older formats an installed render engine draws. Which of the two draws a file is
    /// answered by the machine rather than by the user; see `office_formats::page_engine`.
    Document,
    /// Font files, the second kind the browser draws rather than a decoder: a specimen is
    /// a page of this app's own with the font in it, so a machine without the engine has no
    /// font preview either, and a user who wants none of them has this switch.
    Fonts,
    /// Design documents and projects, previewed from the picture their own format keeps
    /// of the whole document rather than from their layers: a user who wants none of
    /// them has this switch, which is not the switch for pictures even though the
    /// preview is one.
    Design,
    /// Vector drawings — SVG documents, Windows' metafiles, and the preview an
    /// encapsulated PostScript file carries — drawn rather than decoded: an SVG by the
    /// browser engine, the rest by the drawing layer, and none of them by a decoder the
    /// way a picture is, which is why a drawing is sharp at any size the display has.
    ///
    /// SVG is the one kind in this list that is also an entry of the image list — a
    /// `.svg` is a picture's name to every list that reads names — and what draws one is
    /// not a decoder but an engine, so its switch is this one rather than the switch for
    /// pictures; see `svg_preview`.
    Vector,
    /// Three-dimensional models, drawn by an installed f3d rather than by anything here: a mesh, a
    /// CAD exchange document, a point cloud, a scientific dataset — what such a file holds is a
    /// scene, and nothing about one can be decoded into a frame without a renderer. It is the one
    /// kind whose only reader is an engine, which is why it is a kind rather than a half of
    /// another: the switch over it is its own, and a row of its own under `Preview Types` is that
    /// switch. See `DEFAULT_F3D_EXTENSIONS` for what is listed and `f3d_render` for how one is
    /// drawn.
    Models,
    /// Documents this app hands to a render engine rather than reading — CorelDRAW above
    /// all, and the word processors, spreadsheets, presentations and drawings whose own
    /// formats no reader here has. What draws one is LibreOffice where it is installed, and
    /// what comes back is a page; see `libre_formats` for what is listed and
    /// `libreoffice_render` for how it is drawn.
    ///
    /// It is the `Document` kind's second half rather than a switch of its own: what a user
    /// turns off is documents.
    Libre,
    /// Pictures this app hands to an installed ImageMagick rather than decoding — the camera
    /// raw formats above all, which nothing else on a Windows machine opens at all. What
    /// comes back is a PNG, and it is drawn as the picture it is: the picture scale and the
    /// picture backdrop, held in the picture cache. See `magick_formats` for what is listed
    /// and `imagemagick_render` for how one is converted.
    ///
    /// It is the `Images` kind's second half rather than a switch of its own: what a user
    /// turns off is pictures.
    Magick,
    /// Archives this app hands to an installed PeaZip rather than reading — the cabinet files,
    /// isos, disk images, installers and single-stream compressors no reader here has. What
    /// comes back is the archive's own table of contents, read into the shape every other
    /// listing is and drawn as the same page. See `peazip_formats` for what is listed and
    /// `peazip_render` for how one is listed.
    ///
    /// It is the `Archives` kind's second half rather than a switch of its own: what a user
    /// turns off is archives.
    Peazip,
    /// Books this app hands to an installed Calibre rather than reading — the Kindle and
    /// Mobipocket formats above all, the open EPUB, the FictionBook and the scanned book, none of
    /// which the PDF reader here opens. What comes back is a PDF of the book, drawn as a PDF page
    /// is: at the book kind's scale, over the book kind's backdrop, held in the page cache. See
    /// `calibre_formats` for what is listed and `calibre_render` for how one is converted.
    ///
    /// It is the `Ebook` kind's second half rather than a kind of its own: what a user turns off
    /// is books, and what is on screen for either is a page of one. The switch is a row of its own
    /// all the same — the way the picture a converter develops and the page a render engine draws
    /// have theirs — because an engine a user did not install is a setting worth being able to
    /// reach, and because `[calibre]` and the PDF reader answer for different files entirely.
    Calibre,
}

impl PreviewType {
    /// Whether this kind of preview may be shown under the current configuration.
    pub fn enabled(self) -> bool {
        crate::CONFIG
            .lock()
            .map(|config| self.enabled_in(&config))
            .unwrap_or(true)
    }

    /// Whether this kind of preview is switched on in `config`.
    ///
    /// Four of the kinds share a gate with the kind they belong to — a document an engine
    /// drew with the documents, a picture a converter developed with the pictures, an archive
    /// a listing engine read with the archives, and a book an ebook engine converted with the
    /// books — so there is one switch for each pair rather than one for the reader and one for
    /// the engine.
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

    /// Switch this kind of preview on or off, which for the four engine-drawn kinds is the
    /// switch of the kind they belong to — see `enabled_in`.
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

/// What the trigger key does while it is held.
///
/// A preview appears when a file is hovered, so the trigger key is normally what
/// stops that: hold it and nothing previews while it is down. The reverse suits
/// a machine where previews are the exception rather than the rule — hold the key
/// and they appear, let go and they stop — and it is the same gesture either way,
/// which is why one key covers both.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum TriggerKeyMode {
    Disable,
    Enable,
}

impl TriggerKeyMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Disable => "disable",
            Self::Enable => "enable",
        }
    }

    /// Whether a preview may appear while the trigger key is in this state.
    ///
    /// One question, whichever way round the setting is: in `Disable` the key is
    /// what stops previews, so it has to be up; in `Enable` it is the only thing
    /// that starts them, so it has to be down.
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

/// Where in a file a sound starts playing.
///
/// A sound is the one preview that is heard rather than looked at, and a file being listened
/// to is as often a file being listened to *again* as one met for the first time — so where a
/// hover drops the needle is a question of its own, apart from the kind's own switch and from
/// how loud it plays. The four answers are where a pointer crossing a folder of music should
/// land in it: where this app last left it, at the beginning, in the middle, or anywhere at
/// all.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum AudioSeek {
    /// Where the sound was left the last time it was hovered.
    ///
    /// The one answer that is a memory rather than a rule: what it names is a position this
    /// app wrote down for the file, held in memory for the run and under the temp folder
    /// across runs (see `audio_seek`). A file nothing is remembered about — one hovered for
    /// the first time — starts at the beginning, which is what every file did before there
    /// was a setting.
    Remember,
    /// At the beginning, whatever the file is and whatever was heard of it before.
    Start,
    /// Half way in, for a file whose worth is somewhere past its opening.
    Middle,
    /// Anywhere in the file at all, so that a folder of sounds is a different few seconds of
    /// each one every time it is crossed.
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

    /// The way a `config.ini` value names, or `None` for one that names no way of starting a
    /// sound.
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

/// Where a sound starts unless the configuration says otherwise: where it was left the last
/// time it was hovered, which is the answer that makes a folder of music behave the way a
/// player does — the file picked up again rather than begun again.
pub const DEFAULT_AUDIO_SEEK: AudioSeek = AudioSeek::Remember;

/// The band a *pinned* sound's beat card follows, which the ripples drawn over it are gated
/// behind: the top of the band, in hertz, with the bottom fixed at `MIN_BEAT_HZ` — or no band
/// at all.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BeatHz {
    /// The top of the band, in hertz; the bottom is fixed at `MIN_BEAT_HZ`.
    Top(u32),
    /// No band at all: the card's ripples are not drawn.
    Off,
}

impl BeatHz {
    pub fn as_str(self) -> String {
        match self {
            Self::Top(hz) => sanitize_beat_hz(hz).to_string(),
            Self::Off => "off".to_string(),
        }
    }

    /// The band a `config.ini` value names, or `None` for one that is neither `off` nor a
    /// number of hertz.
    pub(crate) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "off" => Some(Self::Off),
            other => other
                .parse::<u32>()
                .ok()
                .map(|hz| Self::Top(sanitize_beat_hz(hz))),
        }
    }

    /// The top of the band, or `None` for a card that follows nothing.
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

/// The band a *pinned* sound's beat card follows unless the configuration says otherwise: a
/// top of `250 Hz`, with the bottom fixed at `MIN_BEAT_HZ`.
pub const DEFAULT_BEAT_HZ: BeatHz = BeatHz::Top(250);

/// Where a *pinned* sound starts unless the configuration says otherwise.
///
/// The pin's own answer to the question `DEFAULT_AUDIO_SEEK` answers for a
/// hover, and deliberately not the same one: a pin is a sound the user asked
/// to hear, which is the one answer of the four that does not have to be a
/// memory for. A pinned file nothing is remembered about therefore starts at
/// the beginning rather than being picked up where a hover left it.
pub const DEFAULT_PIN_MODE_AUDIO_SEEK: AudioSeek = AudioSeek::Start;

/// How far a preview is placed clear of the item it is about.
///
/// A view draws an item's name, and the views that draw their items as rows draw the
/// columns beside it as well — when the row was modified, its type, its size. What a
/// preview has to clear to stay off the name is therefore a choice: nothing, the name
/// where it is drawn, the whole column the name is drawn in, or everything the item
/// draws.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AvoidMode {
    /// A preview is placed where the position alone puts it.
    Off,
    /// A preview is kept clear of the name and nothing else — as far as the name is
    /// drawn, so the rest of the column it sits in may be covered.
    Filename,
    /// A preview is kept clear of the whole column the name is drawn in, as the view
    /// reports it — the `Name` column of a `Details` row, whatever the name takes of
    /// it — so the columns beside it may be covered.
    FilenameColumn,
    /// A preview is kept clear of everything the item draws: its name, and the
    /// columns beside it.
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

    /// The way a `config.ini` value names, or `None` for one that names no way of
    /// keeping a preview off an item.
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

/// How far a preview is kept clear of the item it is about unless the configuration says
/// otherwise: the file's name where it is drawn, which is the one thing a row the pointer
/// is on says about itself.
pub const DEFAULT_AVOID_MODE: AvoidMode = AvoidMode::Filename;

/// Where a preview lands unless the configuration says otherwise: `Best Position` is the
/// app's own answer to where a preview should go — the room the display has rather than
/// wherever the pointer happens to be — and `Follow Cursor` is the other answer.
pub const DEFAULT_FOLLOW_CURSOR: bool = false;

/// Off by default; when on, hover sizing uses full work area and skips placement/Avoid cropping.
pub const DEFAULT_BYPASS_PLACEMENT: bool = false;

/// Whether the trigger key reaches a pinned preview unless the configuration says otherwise:
/// off, which is where the app starts — a pin is a window the user put there, and the key that
/// stops hovers is not read while one is up — and on, the key is what brings a pin down with the
/// previews it stops. It is `Hold to Disable Preview` the setting speaks for; the reverse mode is
/// left as it is (see the `Preview Mode → Trigger Key` submenu).
pub const DEFAULT_TRIGGER_KEY_AFFECT_PIN_MODE: bool = false;

/// Whether a pinned window stays always on top of other windows by default.
pub const DEFAULT_PIN_ALWAYS_ON_TOP: bool = true;

/// Whether `Always on Top` also reaches a detached window: off where the app starts, so a
/// window of its own keeps the answer it was detached with until `Pin Mode → Always on Top →
/// Shared Across Windows` says otherwise (see `pin_always_on_top_for`).
pub const DEFAULT_PIN_ALWAYS_ON_TOP_AFFECT_DETACHED_WINDOW: bool = false;

/// Whether a pin is shown another file while it is up unless the configuration says otherwise:
/// a file the pointer clicks, or one the keyboard selects, becomes what the pin is showing.
///
/// On, which is what makes a pin the thing a Quick Look window is — a window that follows the
/// listing rather than one that has to be closed and taken up again on every file read.
pub const DEFAULT_PIN_UPDATE_ENABLED: bool = true;

/// And whether the pointer's own hover is one of the ways it follows, which the configuration
/// does not ask for by default: off, a pin moves when the user clicks or presses a key, and a
/// pointer crossed over a listing — or parked over another file — leaves it where it is.
pub const DEFAULT_PIN_UPDATE_ON_HOVER: bool = false;

/// Whether a preview update also brings the pin in front of what it was behind, which it does
/// unless the configuration says otherwise: the file the user picks in a listing is the file they
/// are looking at next, and a pin standing behind the listing it is following is a window they
/// would have to find and click before they could see it.
pub const DEFAULT_PIN_UPDATE_MOVE_TO_TOP: bool = true;

/// Whether a double-click on a pinned window puts it in the middle of the screen it stands on:
/// the window's own size kept and its place moved, which for a window fitted to the screen is the
/// place it already stands in — a fit is the whole of the work area's height, so the middle of
/// the screen is a window with no gap above it and none below.
pub const DEFAULT_PIN_DOUBLE_CLICK_CENTER: bool = true;

/// Whether a double-click on a pinned window puts it back to the size the scaling settings ask for
/// the kind it is showing, rather than keeping the size a hand dragged it to: the size a fresh
/// take-up of the file would have been given, at the share its kind's own setting names, in the
/// middle of the screen it stands on. Off, a double-click is the move alone — the size left exactly
/// as the hand left it (see `pin_double_click_center`).
pub const DEFAULT_PIN_DOUBLE_CLICK_RESET_SIZE: bool = true;

/// Whether a pin collapsed into its bubble holds the video it is playing where it is, which it
/// does unless the configuration says otherwise: a bubble is a pin put away, and a film playing
/// on behind one is heard from a window nobody can see. What is held is put back by the pin
/// coming up again, at the second it was stopped at (see the `Pin Mode` submenu).
pub const DEFAULT_PIN_PAUSE_VIDEO: bool = true;

/// And whether it holds a sound, which is the same question asked of the other kind and
/// answered the same way: a card is not read from a bubble either, and a sound is the half of
/// a preview that is heard where nothing of it is seen (see `DEFAULT_PIN_PAUSE_VIDEO`).
pub const DEFAULT_PIN_PAUSE_AUDIO: bool = true;

/// Whether a plain right-click on a pinned window navigates instead of opening its menu:
/// off where the app starts, so a right-click is the menu, as it has always been.
///
/// On, the menu moves to `Ctrl`+right-click and the plain right-click takes the three
/// zones the other image viewer this author wrote navigates by: the left ninth of the
/// frame walks back, the right ninth walks on, and the middle toggles between maximized
/// and the box before it. The caption and a seek bar are never navigation's: a
/// right-click on either stays the menu's, and on a model's picture it stays the model's
/// (see `Pin Mode -> QoL`).
pub const DEFAULT_PIN_CTRL_RIGHT_CLICK_MENU: bool = false;

/// Which windows the pin mode shortcut reaches beyond the focused pin: `Global` lets the pin key
/// answer a standing pin (or bring a bubble back) from wherever the user is working,
/// `ExplorerOnly` keeps that reach to a foreground file listing — Explorer, Everything, Q-Dir and
/// a browse dialog where those are listings — and `InFocusOnly` counts a pin that follows an item
/// focused in a foreground listing's file view (`Update Preview → Follow Selection`) as in focus
/// too, while a press on its chrome — toolbar, navigation pane, address or search bar, title bar
/// — or in an empty folder is no item and not in focus — in `Pin Mode Only` and `Both Mode`
/// alike (see `Pin Mode → Shortcuts` and `pin_key_closes_the_pin`). Raising a pin from a hovered
/// file in a foreground listing is `ExplorerOnly`'s and `InFocusOnly`'s alike.
///
/// A focused pin always answers its own key in every mode; the mode is what the shortcut has
/// beyond that, and a detached window is immune to all three.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinShortcutsMode {
    /// The pin key answers a pin from anywhere on the desktop.
    Global,
    /// The pin key answers a pin only while Explorer or another supported listing is in front.
    ExplorerOnly,
    /// The pin key answers a standing pin only while the pin itself holds the keyboard, the
    /// bubble holds it, or a foreground listing's file view has an item focused that the pin
    /// follows (`Update Preview → Follow Selection`); the listing's chrome, an empty folder and
    /// an unrelated program never reach a pin.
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

    /// The way a `config.ini` value names, or `None` for one that names none of the modes.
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

/// Which windows the pin mode shortcut reaches unless the configuration says otherwise: the pin
/// that holds the keyboard itself, or that follows an item focused in the file view of a supported
/// listing in front, so a key pressed in another program or in the listing's chrome does not close
/// a pin the user is not working in.
pub const DEFAULT_PIN_SHORTCUTS_MODE: PinShortcutsMode = PinShortcutsMode::InFocusOnly;

/// Whether the pin key answers a pin window that does not hold the keyboard: off where the app
/// starts, because `In-Focus Only` is the default mode. On, the shortcut works globally in
/// `Pin Mode Only` and in `Both Mode` alike (see `DEFAULT_PIN_SHORTCUTS_MODE` and
/// `Pin Mode → Shortcuts → Global Mode`).
///
/// On, it is what makes pressing the pin key again take a standing pin down from wherever the
/// user is working, and what lets the same key bring a bubble back where the listing behind it is
/// not the window in front (see `pin_key_closes_the_pin` and `pin_key_restores_bubble`).
pub const DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE: bool = false;

/// Whether `Explorer Only` is the pin shortcut's mode where the app starts: off now that
/// `In-Focus Only` is the default; the older mirror is kept in step with the mode in force
/// (see `DEFAULT_PIN_SHORTCUTS_MODE` and `Pin Mode → Shortcuts → Explorer Only`).
pub const DEFAULT_PIN_SHORTCUTS_EXPLORER_ONLY: bool = false;

/// Whether the pin shortcut's mode — `Global Mode`, `Explorer Only` or `In-Focus Only` —
/// reaches an `Always on Top` pin as well: on where the app starts, so an always-on-top pin is
/// answered by the pin key like any other pin in whichever mode is in force (see
/// `Pin Mode → Shortcuts → Affect Always On Top`).
pub const DEFAULT_PIN_SHORTCUTS_GLOBAL_MODE_AFFECT_ALWAYS_ON_TOP: bool = true;

/// Whether the pin key's own answer wins over a Space shortcut the file on screen has: off where
/// the app starts, so a video's pause, a sound's hold and a document page's own Space stay the
/// key's — and on, the pin key is the pin's own wherever the two collide and the conflicting
/// shortcuts are disabled (see `Pin Mode → Shortcuts → Prioritize Shortcuts`).
///
/// What it overrides is the Space the pin's key table gives to a media pin's play/pause and the
/// Space a Chromium document's page scrolls with; a text field's Space — the find bar and the
/// playlist band's search — is typing and is never taken (see `pin_key_closes_the_pin`).
pub const DEFAULT_PIN_SHORTCUTS_PRIORITIZE: bool = false;

/// Which files a pinned window's own previous/next buttons step through.
///
/// The pin walks its folder rather than its own kind, so the two answers are what the walk is
/// made of. `All` is every file this build could preview, so a `.mp4` sits beside a `.mp3`
/// and the buttons are a way through a folder rather than a way through one kind of it.
/// `Category` narrows the walk to what the pinned file is — a picture, a sound, a document —
/// which is what a folder of mixed work wants, where stepping from a photograph into a video
/// is a different gesture from stepping to the next photograph.
///
/// The two are categories rather than kinds because the kinds are claims: a camera raw and a
/// JPEG are both pictures to anyone walking a folder, and whether the picture was developed
/// by a converter on this machine is not a question the buttons on a caption should ask (see
/// `formats::routing::nav_category`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinNavFileTypes {
    /// Every file this build can preview, whatever kind it is.
    All,
    /// Only the files of the pinned file's own category.
    Category,
}

impl PinNavFileTypes {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::All => "all",
            Self::Category => "category",
        }
    }

    /// The way a `config.ini` value names, or `None` for one that names no set of files.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "all" | "every" | "all files" | "all file types" => Some(Self::All),
            "category" | "same" | "same category" | "same type" => Some(Self::Category),
            _ => None,
        }
    }
}

/// What a walk anchored on a picture steps through: only pictures, so a photo never steps
/// into a film (see `Pin Mode → Navigation → Image`).
pub const DEFAULT_PIN_NAV_IMAGE: PinNavFileTypes = PinNavFileTypes::Category;
/// What a walk anchored on a video steps through: only videos, so a film never steps
/// into a song (see `Pin Mode → Navigation → Video`).
pub const DEFAULT_PIN_NAV_VIDEO: PinNavFileTypes = PinNavFileTypes::Category;
/// What a walk anchored on a sound steps through: only sounds (see `Pin Mode →
/// Navigation → Audio`).
pub const DEFAULT_PIN_NAV_AUDIO: PinNavFileTypes = PinNavFileTypes::Category;
/// What a walk anchored on any other file steps through: every previewable file, so a
/// document walks end to end (see `Pin Mode → Navigation → Others`).
pub const DEFAULT_PIN_NAV_OTHERS: PinNavFileTypes = PinNavFileTypes::All;

/// The key that opens the file a focused pin is showing in its default app: `Enter` by
/// default, so a pin read to its end hands the file over with the key a list answers
/// with. The same spellings the pin and toggle keys accept.
pub const DEFAULT_PIN_OPEN_KEY: &str = "enter";

/// What a pinned window's minimize button puts it away as, unless the configuration says
/// otherwise.
///
/// How much a pinned window's caption says after the file's name: nothing but the name, the
/// facts a file list would show, or those and the facts read out of the file itself (see
/// `Information -> Verbosity -> Pin Mode`).
///
/// It is the caption's own business rather than the file's: the same file pinned says its name
/// and its size, or its name alone, at the user's taste — and the mode is read on every paint of
/// the strip, so a pin already up answers the row the moment it moves.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinInfoMode {
    /// The file's name and nothing else, which is what every caption said before this setting.
    FilenameOnly,
    /// The kind, the size, and the picture or film's own size and length where the file has them.
    Standard,
    /// The same, and what more the file states: an aspect ratio, a film's codec and pace, a
    /// picture's bit depth and pixel format, an EXIF summary, and the file's modified date.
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

    /// The way a `config.ini` value names, or `None` for one that names no mode.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "filename_only" | "filename only" | "name" | "off" | "none" => Some(Self::FilenameOnly),
            "standard" | "default" | "normal" => Some(Self::Standard),
            "verbose" | "full" | "detailed" => Some(Self::Verbose),
            _ => None,
        }
    }
}

/// What a pinned window's caption says after the file's name unless the configuration says
/// otherwise: the standard set of facts, so a caption says what the file is and how large it is
/// without being asked.
pub const DEFAULT_PIN_INFO_MODE: PinInfoMode = PinInfoMode::Standard;

/// How much a hover preview's chrome bar or footer says after the file's name: the standard
/// set of facts, the verbose set, or the verbose set with everything the file states about
/// itself (see `Information -> Verbosity -> Hover Preview`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum HoverInfoMode {
    /// The file's kind, size, a film's length and the picture's or film's own shape.
    Standard,
    /// The same, and what more the file states: aspect ratio, film codec and pace, picture
    /// pixel format, an EXIF summary, and the modified date.
    Verbose,
    /// The same, and the file's creation and access dates plus the metadata rows of every
    /// enabled metadata family. Shown as `More Verbose` in the tray.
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

    /// The way a `config.ini` value names, or `None` for one that names no mode.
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

/// What a hover preview shows in its chrome bar unless the configuration says otherwise:
/// the standard set of facts.
pub const DEFAULT_HOVER_INFO_MODE: HoverInfoMode = HoverInfoMode::Standard;

/// How a hover preview's `Info Panel` arranges the file's details beside or around the
/// preview: one line separated by ` · `, or one to five columns (see `Information -> Info Panel`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum InfoPanelMode {
    /// One line: the file's name and facts on a single line, written like the chrome bar.
    SingleLine,
    OneColumn,
    TwoColumns,
    ThreeColumns,
    FourColumns,
    FiveColumns,
}

impl InfoPanelMode {
    /// The modes in the order the tray lists them on the horizontal (top/bottom) side.
    pub const ALL: [InfoPanelMode; 6] = [
        Self::SingleLine,
        Self::OneColumn,
        Self::TwoColumns,
        Self::ThreeColumns,
        Self::FourColumns,
        Self::FiveColumns,
    ];

    /// The modes the vertical (left/right) side offers: every column arrangement. `Single Line`
    /// is the horizontal side's own line across the preview's width, so it is not listed there.
    pub const VERTICAL: [InfoPanelMode; 5] = [
        Self::OneColumn,
        Self::TwoColumns,
        Self::ThreeColumns,
        Self::FourColumns,
        Self::FiveColumns,
    ];

    /// The modes the tray lists on one side: `horizontal` picks every mode, vertical only the
    /// column arrangements.
    pub fn offered(horizontal: bool) -> &'static [InfoPanelMode] {
        if horizontal {
            &Self::ALL
        } else {
            &Self::VERTICAL
        }
    }

    /// The mode as the vertical side offers it: a vertical setting naming `Single Line` settles
    /// to one column, the first arrangement the vertical side lists.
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

    /// How many columns the columns mode flows its facts into; `None` for the single line.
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

    /// The way a `config.ini` value names, or `None` for one that names no panel mode. The
    /// `preview_footer_*` spellings are the earlier `Preview Footer` names, kept readable so a
    /// file written before the panel was renamed still opens on the mode it chose.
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

/// Where a hover preview's `Info Panel` is placed relative to the preview
/// (see `Information -> Info Panel -> Position`). `Best` lets the layout pick the side that
/// leaves the preview the most room; the other four name the side outright.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum InfoPanelPosition {
    Best,
    Top,
    Bottom,
    Left,
    Right,
}

impl InfoPanelPosition {
    /// The positions in the order the tray lists them.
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

    /// The way a `config.ini` value names, or `None` for one that names no position.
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

/// Where an `Info Panel` goes unless the configuration says otherwise: the layout's own best
/// side.
pub const DEFAULT_INFO_PANEL_POSITION: InfoPanelPosition = InfoPanelPosition::Best;

/// How the facts are arranged on the horizontal (top/bottom) side of the preview unless the
/// configuration says otherwise: one line across the preview's width.
pub const DEFAULT_INFO_PANEL_HORIZONTAL: InfoPanelMode = InfoPanelMode::SingleLine;

/// How the facts are arranged on the vertical (left/right) side of the preview unless the
/// configuration says otherwise: one column beside the preview.
pub const DEFAULT_INFO_PANEL_VERTICAL: InfoPanelMode = InfoPanelMode::OneColumn;

/// The whole `Info Panel` configuration: where the panel goes and how its facts are arranged on
/// the horizontal (top/bottom) and vertical (left/right) sides of the preview.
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

/// Whether a hover preview's `Info Panel` stays in Pin Mode: off where the app starts, so pinning
/// a preview takes its hover chrome down as it always has; on, the panel persists around the
/// pinned preview and follows its updates (see `Information -> Info Panel -> Persist in Pin Mode`).
pub const DEFAULT_HOVER_INFO_PANEL_PERSIST_IN_PIN_MODE: bool = false;

/// What a hover preview is drawn with around its file name: an opaque title bar that takes
/// room from the preview on top of it, a translucent chrome bar over the preview, an info panel
/// carrying the file's name and facts beside or around it, or nothing at all (the default).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum HoverChromeBar {
    /// A normal opaque title bar above the preview, without command buttons; the preview's
    /// pixels are laid out below it, inside the same overall box.
    ChromeBar,
    /// A translucent version of the pin's own chrome bar, without command buttons, drawn over
    /// the top of the preview without shrinking it. Its transparency is `hover_chrome_transparency`.
    ChromeBarTransparent,
    /// An info panel beside or around the preview carrying the file's name and details (see
    /// `InfoPanelStyle`).
    InfoPanel,
    /// No chrome at all on hover previews.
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

    /// Whether this chrome style is the info panel.
    pub fn is_info_panel(self) -> bool {
        matches!(self, Self::InfoPanel)
    }

    /// The way a `config.ini` value names, or `None` for one that names no style.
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

/// What a hover preview wears unless the configuration says otherwise: no chrome at all.
pub const DEFAULT_HOVER_CHROME_BAR: HoverChromeBar = HoverChromeBar::None;

/// How see-through the translucent hover chrome bar is at a fresh installation: a quarter of
/// the way transparent, so the preview behind it shows while the name stays readable.
pub const DEFAULT_HOVER_CHROME_TRANSPARENCY: u32 = 25;

/// Bound a hand-edited transparency to a share of the whole: `0` is solid and `100` is gone.
pub fn sanitize_hover_chrome_transparency(value: u32) -> u32 {
    value.min(100)
}

/// A pin is a window the user put there, and a caption's minimize is how it is put away for a
/// while. There are two places it can go, and they are two different things to want: `Bubble`
/// leaves a small round mark on the desktop where the window stood — a preview put down for a
/// moment, with nothing of this app in the taskbar — and `Taskbar` takes the window off the
/// screen and leaves the app's own button in the taskbar instead, which is the way the rest of
/// the desktop puts a window away.
///
/// It is a question of its own rather than part of the pin because it is about where a window
/// goes rather than what it is, and the same pin wants either answer at different times (see the
/// `Pin Mode → Minimize` submenu).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinMinimizeTo {
    /// Collapse into the round bubble left on the desktop where the minimize button was.
    Bubble,
    /// Take the window off the screen and leave the app in the taskbar until it is brought back.
    Taskbar,
}

impl PinMinimizeTo {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Bubble => "bubble",
            Self::Taskbar => "taskbar",
        }
    }

    /// The way a `config.ini` value names, or `None` for one that names no place to go.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "bubble" | "to bubble" | "balloon" => Some(Self::Bubble),
            "taskbar" | "to taskbar" | "bar" => Some(Self::Taskbar),
            _ => None,
        }
    }
}

/// What a pinned window's minimize leaves unless the configuration says otherwise: the round
/// bubble on the desktop, which is what this app has always done and is the answer that keeps
/// the app out of the taskbar altogether.
pub const DEFAULT_PIN_MINIMIZE_TO: PinMinimizeTo = PinMinimizeTo::Bubble;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinScalingMode {
    UntilResized,
    UseScalingSettings,
}

impl PinScalingMode {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::UntilResized => "until_resized",
            Self::UseScalingSettings => "use_scaling_settings",
        }
    }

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

pub const DEFAULT_PIN_SCALING_MODE: PinScalingMode = PinScalingMode::UntilResized;

/// What a pinned window does when it loses the focus it held: `Nothing` leaves it standing where
/// the user put it, which is what the app has always done, and `Close` takes the pin down as
/// soon as the user moves to another window — Explorer's next item included (see the
/// `Pin Mode → Out of Focus` submenu).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinOutOfFocus {
    /// Leave the pin up when it loses focus, as it always has.
    Nothing,
    /// Close the pin when it loses focus.
    Close,
}

impl PinOutOfFocus {
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Nothing => "nothing",
            Self::Close => "close",
        }
    }

    /// The way a `config.ini` value names, or `None` for one that names neither answer.
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "nothing" | "none" | "off" | "leave" => Some(Self::Nothing),
            "close" | "close pin" | "close on blur" => Some(Self::Close),
            _ => None,
        }
    }
}

/// What a pinned window does when it loses focus unless the configuration says otherwise:
/// nothing, which is what the app has always done and keeps every pin the user has put down
/// standing until it is closed by hand.
pub const DEFAULT_PIN_OUT_OF_FOCUS: PinOutOfFocus = PinOutOfFocus::Nothing;

/// Whether `Out of Focus → Close` also closes an `Always on Top` pin: off where the app starts,
/// so an always-on-top pin is left standing when it loses focus — on, it is closed with the rest
/// (see `Pin Mode → Out of Focus → Affect Always On Top`).
pub const DEFAULT_PIN_OUT_OF_FOCUS_AFFECT_ALWAYS_ON_TOP: bool = false;

/// What this run shows at all, before either gate under it is asked: both hovers and pins,
/// hovers with pins taken up only by promoting a hover already on screen, only hovers, or
/// only pins. The **Preview Mode** submenu at the top of the tray, and the first of
/// the two gates every preview answers to — `preview_enabled` and `pin_enabled` stand *after* it
/// (see `AppConfig::hover_gate_allows` and `AppConfig::pin_gate_allows`), which is what makes the
/// toggle key a second gate rather than a second mode.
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

    /// Whether this mode lets a hover be raised at all, gates asked afterwards.
    pub fn allows_hover(self) -> bool {
        matches!(self, Self::Both | Self::HoverOnly | Self::HoverPromotion)
    }

    /// Whether this mode lets a pin be taken up at all, gates asked afterwards. In
    /// `HoverPromotion` the pin key is still watched and a hover on screen may still be
    /// promoted by it; what the mode refuses is a pin raised with nothing on screen
    /// (see `allows_cold_pin`).
    pub fn allows_pin(self) -> bool {
        matches!(self, Self::Both | Self::PinOnly | Self::HoverPromotion)
    }

    /// Whether this mode lets the pin key raise a pin where no hover is on screen to
    /// promote: the cold press. `HoverPromotion` answers no — there, a press with
    /// nothing alive on screen pins nothing, and only a hover already up (settled, or
    /// settled under an owed promotion) may become the pin.
    pub fn allows_cold_pin(self) -> bool {
        matches!(self, Self::Both | Self::PinOnly)
    }
}

pub const DEFAULT_PREVIEW_MODE: PreviewMode = PreviewMode::Both;

/// What the toggle key turns on and off under the mode: both gates, the hover gate, or the pin
/// gate. The **Preview Mode → Toggle Key** submenu, and a gate *after* the mode rather than a
/// mode of its own: in `Both` the key flips what this names, and in every other mode there is
/// only the one gate standing to flip (the hover gate in `HoverOnly` and `HoverPromotion`, the
/// pin gate in `PinOnly`), so the choice is not offered there (see
/// `tray::toggle_by_the_toggle_key`).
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

pub const DEFAULT_TOGGLE_KEY_TARGET: ToggleKeyTarget = ToggleKeyTarget::HoverOnly;

/// What a *pinned* preview does at the end of its file: stop there, go round to the start of
/// the same file, or step on to the next file. `Pause` is the file left where it ended, the
/// card holding it with a play button; `Loop` replays it; and `Continue` is the next file of
/// the folder, which the pin's own shuffle setting decides between the file beside it and a
/// random one of the same kind — a sound steps on to a sound, a film to a film.
///
/// It is the end of a *playing* file and nothing else: which file a next key or a caption's
/// next press goes to is the walk's own question, asked of the shuffle alone (see
/// `pin_walk`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PinEndOfFile {
    /// Stop at the end of the file, the pin left holding it.
    Pause,
    /// Go round to the start of the same file.
    Loop,
    /// Step to the next file of the folder.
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

    /// The way a `config.ini` value names, or `None` for one that names no end of file. The
    /// words a step was once named by are read as `Continue`, which is the same answer on the
    /// shuffled walk the setting beside it decides (see `ini_mapping`).
    pub(super) fn from_str(value: &str) -> Option<Self> {
        match value.trim().to_ascii_lowercase().as_str() {
            "pause" | "paused" | "stop" | "hold" => Some(Self::Pause),
            "loop" => Some(Self::Loop),
            "continue" | "next" | "to_next" | "to next" | "tonext" => Some(Self::Continue),
            _ => None,
        }
    }
}

/// What a pinned film does at the end of it unless the configuration says otherwise:
/// go round again, which is what a pinned preview did before there was a setting.
pub const DEFAULT_PIN_MODE_VIDEO_END_OF_FILE: PinEndOfFile = PinEndOfFile::Loop;
/// The same for a pinned sound: go round again.
pub const DEFAULT_PIN_MODE_AUDIO_END_OF_FILE: PinEndOfFile = PinEndOfFile::Loop;
/// Whether a pinned film's walk takes the *next* file at random instead of the one beside
/// it: off, where the app starts, is the folder's own order — the order a caption's next
/// button and a forward key have always stepped in.
pub const DEFAULT_PIN_MODE_VIDEO_SHUFFLE: bool = false;
/// The same for a pinned sound's walk.
pub const DEFAULT_PIN_MODE_AUDIO_SHUFFLE: bool = false;
/// Whether a pinned sound's playlist band puts its camera on the file the walk stepped onto —
/// a `Next`, a `Previous`, or the file an end of file goes on to. On where the app starts: a
/// file the hand hears and never touched in the list is a row it has to go looking for, so the
/// band is put on it rather than left where the last file that was picked left it.
pub const DEFAULT_PIN_MODE_AUDIO_CAMERA_FOLLOWS: bool = true;
/// Whether a pinned sound's playlist band is opened for it — `Audio → Pin Mode → Playlist →
/// Always Open Playlist`: a sound taken up pinned comes up with the band under it, the way a
/// hand that opened the band on the last pin left it. Off where the app starts: a band is a
/// list of the folder the hand has to ask for, and a card is the box its hover was.
pub const DEFAULT_PIN_MODE_AUDIO_PLAYLIST_ALWAYS_OPEN: bool = false;
/// And the same for a pinned picture's walk: a folder of pictures is walked in the
/// folder's own order until this is on, the way a film's and a sound's are.
pub const DEFAULT_PIN_MODE_IMAGE_SHUFFLE: bool = false;
/// Whether a hovered film loops: on, a hover goes round; off, it stops at the end.
pub const DEFAULT_VIDEO_LOOP: bool = true;
/// The same for a hovered sound.
pub const DEFAULT_AUDIO_LOOP: bool = true;

#[cfg(test)]
mod tests {
    use super::*;

    /// Every engine the tray can name is one the file can write and read back.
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

    /// And every fallback, including the walk that names no one engine.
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
        // The fallback this replaced named WordCraft alone: its old value now reads as
        // the trio, so a file written before the conversion falls back to the member
        // for the document's family instead of to WordCraft for every family.
        assert_eq!(
            OfficeFallback::from_str("wordcraft"),
            Some(OfficeFallback::ArtCraft)
        );
    }
}
