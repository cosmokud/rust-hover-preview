//! What this machine has: every engine and every codec extension a preview leans on.
//!
//! The answers the machine's own media stack gives — the decoders a video or sound
//! format is played by, and the picture codecs an image format is opened with — are
//! asked once a process and kept below, because what they answer is what the machine
//! *is*: a codec extension installed while the app is running shows up at the next
//! restart, the way every other machine-answer does. The answers asked again are the
//! players' own (see [`refresh`]), because a machine that has just been given one is
//! one that should start using it at the next opening of the menu rather than at the
//! next restart. And the question of whether a document's own application is
//! installed is asked per hover as well: it is what decides where an Office document's
//! page comes from, whether from Office or from the render engine beside it (see
//! `office_formats::app_installed`). It is a registry read like every other probe
//! here, cheap enough to be asked per hover, and asking it again is also what lets an
//! application installed while the app is running be used by the next hover rather
//! than by the next restart.
//!
//! Nothing here starts anything. An Office engine is asked for by its ProgID, which is a
//! registry read rather than a process; a decoder is asked for by enumerating what is
//! registered rather than by decoding; a browser is asked for through the loader's own
//! version query. A probe that started a program would cost more than the answer is worth,
//! and the one for Office would leave an application running behind a menu.

use crate::config::config::{AppConfig, OfficeEngine};
use once_cell::sync::Lazy;
use std::collections::{HashMap, HashSet};
use std::ffi::OsStr;
use std::path::{Path, PathBuf};
use std::sync::{Mutex, OnceLock};
use windows::core::{IUnknown, Interface, GUID};
use windows::Win32::Graphics::Imaging::{
    IWICBitmapCodecInfo, WICComponentEnumerateDefault, WICDecoder,
};
use windows::Win32::Media::MediaFoundation::{
    IMFActivate, MFAudioFormat_AAC, MFAudioFormat_ADTS, MFAudioFormat_ALAC, MFAudioFormat_DTS,
    MFAudioFormat_Dolby_AC3, MFAudioFormat_FLAC, MFAudioFormat_MP3, MFAudioFormat_Opus,
    MFAudioFormat_Vorbis, MFAudioFormat_WMAudioV8, MFAudioFormat_WMAudioV9,
    MFAudioFormat_WMAudio_Lossless, MFMediaType_Audio, MFMediaType_Video, MFStartup, MFTEnumEx,
    MFVideoFormat_AV1, MFVideoFormat_H264, MFVideoFormat_HEVC, MFVideoFormat_MP4V,
    MFVideoFormat_MPEG2, MFVideoFormat_Theora, MFVideoFormat_VP90, MFVideoFormat_WMV3,
    MFSTARTUP_FULL, MFT_CATEGORY_AUDIO_DECODER, MFT_CATEGORY_VIDEO_DECODER, MFT_ENUM_FLAG,
    MFT_ENUM_FLAG_ASYNCMFT, MFT_ENUM_FLAG_HARDWARE, MFT_ENUM_FLAG_LOCALMFT, MFT_ENUM_FLAG_SYNCMFT,
    MFT_REGISTER_TYPE_INFO, MF_VERSION,
};
use windows::Win32::System::Com::{
    CLSIDFromProgID, CoInitializeEx, CoTaskMemFree, COINIT_MULTITHREADED,
};
use windows::Win32::System::Registry::{
    RegCloseKey, RegOpenKeyExW, HKEY, HKEY_LOCAL_MACHINE, KEY_READ,
};

/// The player FFmpeg is recognized by. One probe answers for the whole install: `ffplay`,
/// `ffprobe` and `ffmpeg` arrive together, and the player is the one whose absence a
/// video preview has to answer for.
///
/// Not quite together: a build can ship `ffprobe` and `ffmpeg` and no `ffplay` at all, so a
/// question about what a file holds is asked of [`ffprobe_available`] rather than of this one
/// (see `ffprobe_audio_track`).
const FFPLAY_NAME: &str = "ffplay.exe";

/// The probe FFmpeg is recognized by, where the question is about the file rather than about
/// playing it: a sound's card is drawn from this program's report, and it is on the machine
/// whether or not the player beside it is (see [`ffprobe_available`]).
const FFPROBE_NAME: &str = "ffprobe.exe";

/// And the program a sound's loudness is measured by: the other name normalization asks for, since
/// the install the player comes from is the install the meter comes from (see
/// `normalize_available`).
const FFMPEG_NAME: &str = "ffmpeg.exe";

/// The player mpv is recognized by, and the whole of what is looked for: mpv is an install of
/// its own rather than a part of FFmpeg's, so nothing else of its own is asked the way `ffplay`
/// asks for the whole of FFmpeg's (see `mpv_installs`).
const MPV_NAME: &str = "mpv.exe";

/// The WinRT class the Windows PDF engine is activated through. What is asked of it is
/// whether it is registered at all, which is what the system itself answers activation
/// from: the class is opened with a stream rather than with nothing, so there is no
/// cheaper way to ask it something.
const PDF_ENGINE_CLASS: &str =
    r"SOFTWARE\Microsoft\WindowsRuntime\ActivatableClassId\Windows.Data.Pdf.PdfDocument";

/// The MIME types a codec extension claims a picture format under. A component that
/// reports one of these is the extension being installed, which is the same question the
/// decoder answers when it is handed a file of that kind.
const HEIF_MIME_TYPES: &[&str] = &["image/heic", "image/heif"];
const AVIF_MIME_TYPES: &[&str] = &["image/avif"];
const JXL_MIME_TYPES: &[&str] = &["image/jxl"];
const WEBP_MIME_TYPES: &[&str] = &["image/webp"];

/// The names the Raw Image Extension claims its decoders under. The extension answers for the
/// extensions of a file rather than for one MIME type per camera — a `.nef` and a `.cr3` are the
/// same decoder to it — so a raw is asked about by the names the raws in `[image]` are written
/// with, which is the list the picture codec's own file-extension answer is matched against.
const RAW_EXTENSIONS: &[&str] = &[
    "3fr", "ari", "arq", "arw", "cr2", "cr3", "crw", "dcr", "dng", "erf", "fff", "iiq", "k25",
    "kdc", "mdc", "mef", "mos", "mrw", "nef", "nrw", "orf", "pef", "raf", "raw", "rw2", "rwl",
    "sr2", "srf", "srw", "x3f",
];

/// Whether a name is one of the camera raws, by its extension alone.
///
/// The picture path asks this to tell a codec's quiet failure from a picture of the
/// dark: a raw developed to an all-black frame is a decode that failed, and the engine
/// behind the reader is owed its turn. It is the same list the Raw Image Extension is
/// asked about by, so a name that is a raw here is a raw there.
pub(crate) fn is_raw_extension(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| extension.to_ascii_lowercase())
        .is_some_and(|extension| RAW_EXTENSIONS.contains(&extension.as_str()))
}

/// What a decoder may be registered as. The transcode-only and post-process flags are
/// left out: neither is a decoder a preview could play a file through.
const DECODER_ENUM_FLAGS: MFT_ENUM_FLAG = MFT_ENUM_FLAG(
    MFT_ENUM_FLAG_SYNCMFT.0
        | MFT_ENUM_FLAG_ASYNCMFT.0
        | MFT_ENUM_FLAG_HARDWARE.0
        | MFT_ENUM_FLAG_LOCALMFT.0,
);

/// Where each thing a machine can be missing is got from: the pages the README names for them,
/// kept beside the rows so that picking one opens exactly what the README tells a user to
/// install rather than a search for it.
///
/// The `apps.microsoft.com` ones are the Store's own pages and are opened as pages: what a row
/// hands over is a link, and what answers it is the browser the user already has.
const FFMPEG_PAGE: &str = "https://ffmpeg.org/download.html";
/// mpv's own installation page, which is what the README names for it too. mpv publishes no
/// installer of its own — every Windows build on that page is an unofficial third-party one, as
/// the page says — so this is the page that lists them rather than a download of mpv's own.
const MPV_PAGE: &str = "https://mpv.io/installation/";
const MPEG2_PAGE: &str = "https://apps.microsoft.com/detail/9N95Q1ZZPMH4";
const HEVC_PAGE: &str = "https://apps.microsoft.com/detail/9N4WGH0Z6VHQ";
const VP9_PAGE: &str = "https://apps.microsoft.com/detail/9N4D0MSMP0PT";
const AV1_PAGE: &str = "https://apps.microsoft.com/detail/9MVZQVXJBQ9V";
/// The one package that carries both halves of the Ogg family: Theora for a video and Vorbis
/// and Opus for a sound are the same extension, which is why the rows for all three name it.
const THEORA_PAGE: &str = "https://apps.microsoft.com/detail/9N5TDP8VCMHS";
const HEIF_PAGE: &str = "https://apps.microsoft.com/detail/9PMMSR1CGPWG";
const JXL_PAGE: &str = "https://apps.microsoft.com/detail/9MZPRTH5C0TB";
const WEBP_PAGE: &str = "https://apps.microsoft.com/detail/9PG2DK419DRG";
/// The one Store package that decodes every camera raw, from `3fr` to `x3f`.
const RAW_PAGE: &str = "https://apps.microsoft.com/detail/9NCTDW2W1BH8";
const LIBREOFFICE_PAGE: &str = "https://www.libreoffice.org/download/";
const WORDCRAFT_PAGE: &str = "https://getartcraft.com/apps/wordcraft";
const GRID_CRAFT_PAGE: &str = "https://getartcraft.com/apps/gridcraft";
const DECK_CRAFT_PAGE: &str = "https://getartcraft.com/apps/deckcraft";
const IMAGEMAGICK_PAGE: &str = "https://imagemagick.org/download/";
const PEAZIP_PAGE: &str = "https://peazip.github.io/peazip-64bit.html";
const CALIBRE_PAGE: &str = "https://calibre-ebook.com/download_windows";
/// f3d's releases page, which is where its Windows installer is downloaded from rather than a
/// download page of its own.
const F3D_PAGE: &str = "https://github.com/f3d-app/f3d/releases";

/// The `winget` package id of each engine this app can install itself, kept beside the pages for
/// the same reason those are: one table says where a missing engine is got from, along both roads
/// a row offers — the page a browser opens, and the install a background `winget` runs. A Store
/// package has no id here: installing one needs the Store's own context, which this app has no way
/// to stand in for.
const MPV_WINGET: &str = "shinchiro.mpv";
const FFMPEG_WINGET: &str = "Gyan.FFmpeg";
const LIBREOFFICE_WINGET: &str = "TheDocumentFoundation.LibreOffice";
const WORDCRAFT_WINGET: &str = "ArtCraft.WordCraft";
const GRID_CRAFT_WINGET: &str = "ArtCraft.GridCraft";
const DECK_CRAFT_WINGET: &str = "ArtCraft.DeckCraft";
const IMAGEMAGICK_WINGET: &str = "ImageMagick.ImageMagick";
const PEAZIP_WINGET: &str = "Giorgiotani.Peazip";
const CALIBRE_WINGET: &str = "calibre.calibre";
const F3D_WINGET: &str = "f3d-app.f3d";

/// One row of the tray's `Components` submenu: what the engine or codec is called, whether this
/// machine has it, and where it is got from where it does not.
pub struct Row {
    pub name: &'static str,
    pub available: bool,
    /// Where a row this machine does not have is got from: the page the README names for it,
    /// opened in the browser when the row is picked. `None` where there is nowhere to send
    /// anyone — a component Windows ships, and an application this app cannot point at — and,
    /// for the two picture formats that arrive in two packages, the page of whichever package
    /// this machine is missing.
    pub link: Option<&'static str>,
    /// The `winget` package that installs it, where this app knows of one: what the `Components →
    /// Install` submenu offers, and the only rows that submenu lists. `None` for a codec or a
    /// component this app cannot install itself — the Store's extensions and Windows' own parts
    /// alike.
    pub winget: Option<&'static str>,
}

/// The engines and the codecs a video preview leans on.
///
/// H.264, MPEG-4 and WMV are what Windows 11 decodes out of the box, and they are listed
/// so that the rows under them read as what they are: what a machine usually has to be
/// given. Those four are the Microsoft Store's free video extensions, one package each.
pub fn video() -> Vec<Row> {
    vec![
        // The third player a video can be played by, listed above FFmpeg's because it is the one
        // `Best` prefers where it is installed (see `video_hw::VIDEO_ENGINES`). It is an install
        // of its own rather than a part of FFmpeg's, and the page it names is mpv's own
        // installation page — the place the Windows builds are listed, since mpv ships no
        // installer itself (see `MPV_PAGE`).
        Row {
            name: "MPV",
            available: mpv_available() || installed_by_winget(MPV_WINGET),
            link: Some(MPV_PAGE),
            winget: Some(MPV_WINGET),
        },
        Row {
            name: "FFmpeg (ffplay)",
            available: ffplay_available() || installed_by_winget(FFMPEG_WINGET),
            link: Some(FFMPEG_PAGE),
            winget: Some(FFMPEG_WINGET),
        },
        Row {
            name: "Windows Media Foundation",
            available: mf_started(),
            link: None,
            winget: None,
        },
        Row {
            name: "H.264",
            available: video_decoder(&MFVideoFormat_H264),
            link: None,
            winget: None,
        },
        // One row for the two, because one decoder answers for both: Windows' MPEG-4
        // Part 2 decoder is what plays a DivX or Xvid file as well.
        Row {
            name: "MPEG-4 / WMV",
            available: video_decoder(&MFVideoFormat_MP4V) || video_decoder(&MFVideoFormat_WMV3),
            link: None,
            winget: None,
        },
        Row {
            name: "MPEG-2",
            available: video_decoder(&MFVideoFormat_MPEG2),
            link: Some(MPEG2_PAGE),
            winget: None,
        },
        Row {
            name: "HEVC (H.265)",
            available: video_decoder(&MFVideoFormat_HEVC),
            link: Some(HEVC_PAGE),
            winget: None,
        },
        Row {
            name: "VP9",
            available: video_decoder(&MFVideoFormat_VP90),
            link: Some(VP9_PAGE),
            winget: None,
        },
        Row {
            name: "AV1",
            available: video_decoder(&MFVideoFormat_AV1),
            link: Some(AV1_PAGE),
            winget: None,
        },
        Row {
            name: "Theora (Ogg)",
            available: video_decoder(&MFVideoFormat_Theora),
            link: Some(THEORA_PAGE),
            winget: None,
        },
    ]
}

/// The engines and the codecs a sound preview leans on.
///
/// The same shape as the video list above it: what Windows decodes out of the box is listed
/// first, and what a machine usually has to be given after it. The decoders are asked of the
/// machine rather than told to it — one package carries the whole Ogg family, and FFmpeg is
/// what plays everything neither it nor Windows reads — and the rows are the codecs a file is
/// most likely to hold, not every format the list of sound names has an entry for.
///
/// The one row that is not a decoder is the engine Windows has, which is what plays a sound
/// where a decoder above it reaches one, and which is what a hover on such a file is played
/// by: a machine with no Media Foundation at all is a machine whose sounds are played by
/// FFmpeg or not at all.
pub fn audio() -> Vec<Row> {
    vec![
        Row {
            name: "FFmpeg (ffplay)",
            available: ffplay_available() || installed_by_winget(FFMPEG_WINGET),
            link: Some(FFMPEG_PAGE),
            winget: Some(FFMPEG_WINGET),
        },
        Row {
            name: "Windows Media Foundation",
            available: mf_started(),
            link: None,
            winget: None,
        },
        Row {
            name: "MP3",
            available: audio_decoder(&MFAudioFormat_MP3),
            link: None,
            winget: None,
        },
        // One row for the two spellings of AAC, because one decoder answers for both: an
        // `.aac` file is the raw stream and an `.m4a` the same codec in a container.
        Row {
            name: "AAC / M4A",
            available: audio_decoder(&MFAudioFormat_AAC) || audio_decoder(&MFAudioFormat_ADTS),
            link: None,
            winget: None,
        },
        // And one for the WMA family, whose three decoders are one format to a person.
        Row {
            name: "WMA",
            available: audio_decoder(&MFAudioFormat_WMAudioV8)
                || audio_decoder(&MFAudioFormat_WMAudioV9)
                || audio_decoder(&MFAudioFormat_WMAudio_Lossless),
            link: None,
            winget: None,
        },
        Row {
            name: "FLAC",
            available: audio_decoder(&MFAudioFormat_FLAC),
            link: None,
            winget: None,
        },
        Row {
            name: "ALAC",
            available: audio_decoder(&MFAudioFormat_ALAC),
            link: None,
            winget: None,
        },
        // The one row here that is a package rather than something Windows ships: Vorbis and
        // Opus are the Ogg family's audio half, and the extension that carries Theora carries
        // them (see `THEORA_PAGE`).
        Row {
            name: "Vorbis & Opus (Ogg)",
            available: audio_decoder(&MFAudioFormat_Vorbis) || audio_decoder(&MFAudioFormat_Opus),
            link: Some(THEORA_PAGE),
            winget: None,
        },
        Row {
            name: "Dolby Digital (AC-3)",
            available: audio_decoder(&MFAudioFormat_Dolby_AC3),
            link: None,
            winget: None,
        },
        Row {
            name: "DTS",
            available: audio_decoder(&MFAudioFormat_DTS),
            link: None,
            winget: None,
        },
    ]
}

/// The picture formats this app has no decoder of its own for — the ones a codec
/// extension is needed for.
///
/// A `.heic` and an `.avif` are both a HEIF container, so both need the HEIF extension;
/// what the two do not share is the compression inside it — HEVC for one, AV1 for the
/// other — which is why each asks for the container *and* its own decoder. It is the
/// two-package answer the README gives, asked of the machine rather than told to it.
///
/// WebP and the camera raws are the two rows the README calls optional, and the two the app
/// could preview without: a still WebP is decoded by the libwebp in the binary and a raw by an
/// installed ImageMagick. They are rows all the same, because a row is a fact about the machine
/// rather than about the app, and a missing one carries the page its extension is installed from.
pub fn images() -> Vec<Row> {
    let heif = image_codec(HEIF_MIME_TYPES);
    let hevc = video_decoder(&MFVideoFormat_HEVC);
    let av1 = video_decoder(&MFVideoFormat_AV1);
    let webp = image_codec(WEBP_MIME_TYPES);
    let raw = image_codec_extension(RAW_EXTENSIONS);

    let heif_available = heif && hevc;
    let avif_available = image_codec(AVIF_MIME_TYPES) || (heif && av1);

    vec![
        Row {
            name: "HEIF (HEIC)",
            available: heif_available,
            // Two packages carry this format — the container and the compression inside it —
            // and a row opens one page, so what is offered is the page for whichever of the
            // two is missing: the container's extension where there is no container, and the
            // codec's where only the codec is gone.
            link: if heif_available {
                None
            } else if !heif {
                Some(HEIF_PAGE)
            } else {
                Some(HEVC_PAGE)
            },
            winget: None,
        },
        Row {
            name: "AVIF",
            available: avif_available,
            // The same two-package answer as the row above, with AV1 in the codec's place.
            link: if avif_available {
                None
            } else if !heif {
                Some(HEIF_PAGE)
            } else {
                Some(AV1_PAGE)
            },
            winget: None,
        },
        Row {
            name: "JPEG XL",
            available: image_codec(JXL_MIME_TYPES),
            link: Some(JXL_PAGE),
            winget: None,
        },
        // The one picture here this app could show without any codec at all: it carries its
        // own libwebp, which plays an animated one and decodes a still one where the codec is
        // missing. The row still asks the machine rather than answering for itself, because
        // what the group is a list of is what the machine has — and the README names the
        // extension as optional, which is what a missing row's page says (see `WEBP_PAGE`).
        Row {
            name: "WebP",
            available: webp,
            link: Some(WEBP_PAGE),
            winget: None,
        },
        // One row for every camera raw, because one package decodes them all: the Raw Image
        // Extension answers for the whole list from `3fr` to `x3f`. Like WebP it is optional —
        // an installed ImageMagick develops a raw without it, and is the reader the app leans
        // on where the codec is missing (see `imagemagick_render`) — and a row that is missing
        // is offered the page the extension is installed from.
        Row {
            name: "Camera Raw (3FR\u{2013}X3F)",
            available: raw,
            link: Some(RAW_PAGE),
            winget: None,
        },
    ]
}

/// The engines a preview leans on rather than a codec: the ones that draw a document, a
/// specimen or a page, the one that develops a picture, and the ones that draw a page of a
/// document Office owns.
pub fn engines() -> Vec<Row> {
    vec![
        Row {
            name: "WebView2 Runtime",
            available: crate::engines::webview_preview::is_available(),
            link: None,
            winget: None,
        },
        Row {
            name: "LibreOffice",
            available: crate::engines::libreoffice_render::available()
                || installed_by_winget(LIBREOFFICE_WINGET),
            link: Some(LIBREOFFICE_PAGE),
            winget: Some(LIBREOFFICE_WINGET),
        },
        Row {
            name: "WordCraft",
            available: crate::engines::cli_office_render::available(OfficeEngine::WordCraft)
                || installed_by_winget(WORDCRAFT_WINGET),
            link: Some(WORDCRAFT_PAGE),
            winget: Some(WORDCRAFT_WINGET),
        },
        Row {
            name: "GridCraft",
            available: crate::engines::cli_office_render::available(OfficeEngine::GridCraft)
                || installed_by_winget(GRID_CRAFT_WINGET),
            link: Some(GRID_CRAFT_PAGE),
            winget: Some(GRID_CRAFT_WINGET),
        },
        Row {
            name: "DeckCraft",
            available: crate::engines::cli_office_render::available(OfficeEngine::DeckCraft)
                || installed_by_winget(DECK_CRAFT_WINGET),
            link: Some(DECK_CRAFT_PAGE),
            winget: Some(DECK_CRAFT_WINGET),
        },
        Row {
            name: "ImageMagick",
            available: crate::engines::imagemagick_render::available()
                || installed_by_winget(IMAGEMAGICK_WINGET),
            link: Some(IMAGEMAGICK_PAGE),
            winget: Some(IMAGEMAGICK_WINGET),
        },
        Row {
            name: "PeaZip",
            available: crate::engines::peazip_render::available()
                || installed_by_winget(PEAZIP_WINGET),
            link: Some(PEAZIP_PAGE),
            winget: Some(PEAZIP_WINGET),
        },
        Row {
            name: "Calibre",
            available: crate::engines::calibre_render::available()
                || installed_by_winget(CALIBRE_WINGET),
            link: Some(CALIBRE_PAGE),
            winget: Some(CALIBRE_WINGET),
        },
        // f3d is the engine whose answer is cached apart from the configuration, and the one cache
        // `refresh` clears: an install from this menu is a program the next hover draws with rather
        // than one the next start finds (see `f3d_render::installations`).
        Row {
            name: "f3d",
            available: crate::formats::f3d_render::available() || installed_by_winget(F3D_WINGET),
            link: Some(F3D_PAGE),
            winget: Some(F3D_WINGET),
        },
        // The Office applications are the one group here with no page to open: they are not
        // free downloads, so a row that is missing one stays a row that cannot be picked.
        Row {
            name: "Microsoft Word",
            available: prog_id_installed("Word.Application"),
            link: None,
            winget: None,
        },
        Row {
            name: "Microsoft Excel",
            available: prog_id_installed("Excel.Application"),
            link: None,
            winget: None,
        },
        Row {
            name: "Microsoft PowerPoint",
            available: prog_id_installed("PowerPoint.Application"),
            link: None,
            winget: None,
        },
        Row {
            name: "Windows PDF Engine",
            available: winrt_class_registered(PDF_ENGINE_CLASS),
            link: None,
            winget: None,
        },
    ]
}

/// Ask again, which is what the tray's menu build does before it lists the answers.
///
/// The answers that are cleared are the players' own — FFmpeg's player and the meter and the
/// player a sound's loudness is measured and applied with, and mpv — because they are asked on
/// every video hover and every sound hover, and a hover must not go looking through the `PATH`
/// for them: opening the menu is what lets a machine that has just been given one of them use
/// it, rather than a restart. Every other probe is answered from the answers the process keeps
/// (see `ProbedCodec`), or read from the registry as it is asked.
pub fn refresh() {
    if let Ok(mut cached) = FFPLAY.lock() {
        *cached = None;
    }

    if let Ok(mut cached) = FFPROBE.lock() {
        *cached = None;
    }

    if let Ok(mut cached) = MPV.lock() {
        *cached = None;
    }

    if let Ok(mut cached) = NORMALIZE.lock() {
        *cached = None;
    }

    crate::formats::f3d_render::refresh();
}

/// Whether the FFMPEG engine is deliberately turned off via environment variable.
///
/// Checked via `RHP_DISABLE_FFMPEG` or `DISABLE_FFMPEG`. Accepts truthy values:
/// `1`, `true`, `yes`, `on`. Used for diagnosis to force fallback to native or alternative engines.
pub fn ffmpeg_disabled() -> bool {
    let is_truthy = |var: &str| {
        std::env::var(var)
            .ok()
            .map(|val| {
                let val = val.trim().to_ascii_lowercase();
                val == "1" || val == "true" || val == "yes" || val == "on"
            })
            .unwrap_or(false)
    };
    is_truthy("RHP_DISABLE_FFMPEG") || is_truthy("DISABLE_FFMPEG")
}

/// The path a setting names, where it names one: trimmed the way `config.ini` is read, and
/// empty for nobody's pick.
fn chosen_path(text: &str) -> Option<&Path> {
    let text = text.trim();
    (!text.is_empty()).then(|| Path::new(text))
}

/// The `ffmpeg_path` in force now, for a caller with no configuration in hand: the one lock
/// the plain answers below take, dropped before the machine is asked anything.
fn ffmpeg_path_now() -> String {
    crate::CONFIG
        .lock()
        .map(|config| config.ffmpeg_path.clone())
        .unwrap_or_default()
}

/// The `mpv_path` in force now, the way [`ffmpeg_path_now`] asks it.
fn mpv_path_now() -> String {
    crate::CONFIG
        .lock()
        .map(|config| config.mpv_path.clone())
        .unwrap_or_default()
}

/// The kept answer to a question asked under `key`, where the kept answer is one asked under
/// that same key: a pick is a different question from the default it replaced.
fn cached_answer(slot: &Mutex<Option<(String, bool)>>, key: &str) -> Option<bool> {
    if let Ok(cached) = slot.lock() {
        if let Some((asked, answer)) = &*cached {
            if asked == key {
                return Some(*answer);
            }
        }
    }

    None
}

/// Keep an answer, under the key it was asked with.
fn remember_answer(slot: &Mutex<Option<(String, bool)>>, key: &str, answer: bool) {
    if let Ok(mut cached) = slot.lock() {
        *cached = Some((key.to_string(), answer));
    }
}

/// Whether `ffplay.exe` is on this machine, and so whether a video preview is played by
/// FFmpeg rather than by the engine Windows has.
///
/// The answer is kept between hovers: it is asked for every video a pointer lands on, and
/// the `PATH` is a list of directories rather than a question. [`refresh`] is what asks it
/// again.
pub fn ffplay_available() -> bool {
    ffplay_available_for(&ffmpeg_path_now())
}

/// Whether `ffplay.exe` is on this machine under `config`: the picked folder where it holds
/// the player, the detected installations otherwise.
///
/// It exists for a caller already holding the configuration — the routing question and the
/// engine walk at a reload — because asking [`ffplay_available`] there would take the lock
/// again (see `libreoffice_render::available_in`).
pub fn ffplay_available_in(config: &AppConfig) -> bool {
    ffplay_available_for(&config.ffmpeg_path)
}

fn ffplay_available_for(chosen: &str) -> bool {
    if ffmpeg_disabled() {
        return false;
    }

    if let Some(answer) = cached_answer(&FFPLAY, chosen) {
        return answer;
    }

    let answer = ffmpeg_named_program(chosen_path(chosen), FFPLAY_NAME).is_some();

    remember_answer(&FFPLAY, chosen, answer);

    answer
}

/// Whether `ffprobe.exe` is on this machine, and so whether a sound this process cannot decode
/// can still be read for what it holds.
///
/// It is asked apart from [`ffplay_available`] because they are two questions about two programs
/// that do not always arrive together: gating the probe on the player took every fact off a FLAC's
/// card and refused the file a preview for the whole run, on a machine that could read the file
/// perfectly well. Kept between hovers and cleared by [`refresh`] the way the player's is.
pub fn ffprobe_available() -> bool {
    ffprobe_available_for(&ffmpeg_path_now())
}

fn ffprobe_available_for(chosen: &str) -> bool {
    if ffmpeg_disabled() {
        return false;
    }

    if let Some(answer) = cached_answer(&FFPROBE, chosen) {
        return answer;
    }

    let answer = ffmpeg_named_program(chosen_path(chosen), FFPROBE_NAME).is_some();

    remember_answer(&FFPROBE, chosen, answer);

    answer
}

/// Whether `mpv.exe` is anywhere this machine and this app know to look, and so whether a video
/// preview is played by mpv rather than by the engine Windows has.
///
/// The answer is kept between hovers the way FFmpeg's player's is, and for the same reason: it
/// is asked for every video a pointer lands on, and the places it is asked about are a list of
/// directories rather than a question. [`refresh`] is what asks it again.
pub fn mpv_available() -> bool {
    mpv_available_for(&mpv_path_now())
}

/// Whether mpv is on this machine under `config`: the picked `mpv.exe` while it is still a
/// file — a portable copy detection does not know is installed in every sense that matters
/// here — and the detected installations otherwise (see [`ffplay_available_in`]).
pub fn mpv_available_in(config: &AppConfig) -> bool {
    mpv_available_for(&config.mpv_path)
}

fn mpv_available_for(chosen: &str) -> bool {
    if let Some(answer) = cached_answer(&MPV, chosen) {
        return answer;
    }

    let answer = resolve_mpv(chosen_path(chosen), &mpv_installs()).is_some();

    remember_answer(&MPV, chosen, answer);

    answer
}

/// Whether a sound's loudness can be measured and applied on this machine: the meter that measures
/// it and the player that applies the gain to it are one install, and both of them have to be
/// here for the tray's `Normalize` row to be anything but a switch that cannot act.
///
/// **It is the one question here that needs FFmpeg whatever engine plays the file.** `ebur128` is
/// an FFmpeg filter and a gain is applied by naming one, so a film mpv plays is played through
/// mpv's bridge to the same libavfilter and the measurement is still `ffmpeg`'s pass (see
/// `audio_engine::measure_audio_loudness`). Nothing else a preview of a film needs — its shape, its
/// length, its seek, its hold, its subtitles — is asked of FFmpeg at all when mpv is the player.
///
/// It is asked the way the player's own answer is asked and kept the same way — an install that
/// arrives while the app is running is picked up by the next opening of the menu rather than at
/// the next restart (see [`refresh`]).
pub fn normalize_available() -> bool {
    normalize_available_for(&ffmpeg_path_now())
}

fn normalize_available_for(chosen: &str) -> bool {
    if ffmpeg_disabled() {
        return false;
    }

    if let Some(answer) = cached_answer(&NORMALIZE, chosen) {
        return answer;
    }

    let answer = ffmpeg_named_program(chosen_path(chosen), FFPLAY_NAME).is_some()
        && ffmpeg_named_program(chosen_path(chosen), FFMPEG_NAME).is_some();

    remember_answer(&NORMALIZE, chosen, answer);

    answer
}

/// Whether the engine Windows has is the *only* player this machine has for a video: nothing of
/// FFmpeg's is installed, so a file the engine cannot open is a file nothing plays.
///
/// The direction of the preference is the other way round from what the name suggests, and worth
/// stating once here because the whole of the routing follows from it: this is **not** "the engine
/// plays video natively, so use it". Where FFmpeg *is* installed every video goes to FFmpeg
/// regardless — hardware decode is worth more than the ergonomics of a pause this engine answers
/// better — so this is a statement about the machine's *lack* of a player rather than about the
/// engine's ability.
///
/// **Nothing asks it since the engine choice became a setting** (see `video_hw::resolve_video_engine`):
/// the router asks `ffplay_available` about the engine it is considering rather than about the
/// machine as a whole, because a user may name the media engine on a machine where FFmpeg is
/// installed. It is kept rather than dropped — it is the machine's own answer to the question the
/// layout and the renderer used to ask together, and it is still how a second caller would ask it.
#[allow(dead_code)]
pub fn plays_video_natively() -> bool {
    !ffplay_available()
}

/// Whether the media stack is up, and with it every decoder this machine has.
///
/// Media Foundation is started once for the process and never shut down: it is the library
/// every codec lives in, the app may need it at any moment, and the count it keeps is the
/// process's own. Starting it is also what asks the question — a machine where it will not
/// start is a machine with no media engine, and every video below that depends on one is
/// answered with no.
pub fn mf_started() -> bool {
    initialize_apartment();

    *MEDIA_FOUNDATION.get_or_init(|| unsafe { MFStartup(MF_VERSION, MFSTARTUP_FULL).is_ok() })
}

/// The apartment a thread has to be in before it can hold anything the media stack makes.
///
/// It is asked for per thread, which is why it is not inside the `OnceLock` above: the
/// library is started once for the process, while an apartment is the thread's own. Two
/// threads reach the media stack from here — the worker that measures a file and the
/// preview thread that plays it — and a thread that never asked for an apartment is a
/// thread whose objects cannot be made at all.
///
/// What is promised here is only that the thread ends up in an apartment of some kind,
/// whichever one it arrived in. A concurrency model is fixed once it is chosen, so this is
/// an offer rather than a change, and the multi-threaded one is refused on any thread that
/// already has another. The tray's own main thread is answered with `RPC_E_CHANGED_MODE`
/// every time — `main` puts that thread in a single-threaded apartment before any of this
/// runs — and the answer is discarded on purpose. The decoders enumerated from there are
/// therefore enumerated in a single-threaded apartment, which is where they are wanted.
///
/// Treating that refusal as a failure is the wrong turn to make here. What the callers
/// hold is the library's started flag rather than this request's result, so a refusal read
/// as "this machine has no media engine" and every decoder dropped out of the tray's
/// `Components` submenu — on every machine, not the odd one, because the tray's own thread is
/// always a single-threaded apartment. Enumerating decoders from it works.
fn initialize_apartment() {
    thread_local! {
        static DONE: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
    }

    DONE.with(|done| {
        if done.replace(true) {
            return;
        }

        unsafe {
            let _ = CoInitializeEx(None, COINIT_MULTITHREADED);
        }
    });
}

/// The folder an FFmpeg program is taken from, where the setting points at one: the folder
/// of any of the three programs in it, or the folder itself where the setting names a folder
/// — both spellings a hand-edited `config.ini` can carry.
fn ffmpeg_folder_of(chosen: &Path) -> Option<PathBuf> {
    if chosen.is_dir() {
        return Some(chosen.to_path_buf());
    }

    chosen.parent().map(Path::to_path_buf)
}

/// One of FFmpeg's three programs, by its name: the one in the folder `chosen` points at
/// where that folder holds it, and the first detected one otherwise.
///
/// The folder is asked per program rather than once for the install: a build can ship
/// `ffprobe` and no player (see [`ffprobe_available`]), so a folder holding the probe and
/// not the player still answers probe questions while the player comes from detection — and
/// a folder that has lost a program since it was picked degrades that way rather than
/// refusing the install whole. A picked folder is accepted for use as it stands at launch;
/// the tray's picker is the stricter gate, refusing a folder that does not hold all three.
///
/// `RHP_DISABLE_FFMPEG` disables the picked folder with the detected ones: it is a switch
/// about FFmpeg, not about where FFmpeg was found.
pub fn ffmpeg_named_program(chosen: Option<&Path>, name: &str) -> Option<PathBuf> {
    if ffmpeg_disabled() && matches!(name, FFMPEG_NAME | FFPLAY_NAME | FFPROBE_NAME) {
        return None;
    }

    if let Some(folder) = chosen.and_then(ffmpeg_folder_of) {
        let program = folder.join(name);
        if program.is_file() {
            return Some(program);
        }
    }

    ffmpeg_folders()
        .into_iter()
        .map(|folder| folder.join(name))
        .find(|program| program.is_file())
}

/// The `ffplay.exe` a launch runs here and now: the picked folder's player where it has
/// one, the first detected installation's otherwise (see [`ffmpeg_named_program`]).
pub fn ffplay_program() -> Option<PathBuf> {
    ffmpeg_named_program(chosen_path(&ffmpeg_path_now()), FFPLAY_NAME)
}

/// The `ffprobe.exe` a launch runs here and now, the way [`ffplay_program`] asks it.
pub fn ffprobe_program() -> Option<PathBuf> {
    ffmpeg_named_program(chosen_path(&ffmpeg_path_now()), FFPROBE_NAME)
}

/// The `ffmpeg.exe` a launch runs here and now, the way [`ffplay_program`] asks it.
pub fn ffmpeg_program() -> Option<PathBuf> {
    ffmpeg_named_program(chosen_path(&ffmpeg_path_now()), FFMPEG_NAME)
}

/// Every FFmpeg installation this machine has where this app knows to look, by the
/// `ffplay.exe` in each one's folder, in the order they are looked for and with no folder
/// twice.
///
/// The player is the pointer because it is the program a video preview is played by and the
/// one the FFmpeg engine choice is asked of (see `VideoEngine::installed`): a folder holding
/// the probe or the meter alone is a partial build, not an install a film can be handed to,
/// and its programs are still found per name by [`ffmpeg_named_program`] where detection
/// asks for them. The folders are the app's own, then the `PATH`'s, then the one folder a
/// `winget` install writes and the `PATH` may not carry yet (see `ffmpeg_folders`).
pub fn ffmpeg_installs() -> Vec<PathBuf> {
    let mut seen: HashSet<String> = HashSet::new();
    let mut installs = Vec::new();

    for folder in ffmpeg_folders() {
        let program = folder.join(FFPLAY_NAME);
        if !program.is_file() {
            continue;
        }
        // The same folder reached twice — the app's folder on the `PATH`, a `winget` bin
        // the installer also put on the `PATH` — is one install, however it was spelled:
        // the canonical path is the key where the machine answers it, and the folded
        // spelling where it does not.
        let key = program
            .canonicalize()
            .unwrap_or(program.clone())
            .to_string_lossy()
            .to_ascii_lowercase();
        if seen.insert(key) {
            installs.push(program);
        }
    }

    installs
}

/// The folders an FFmpeg program may be in, in the order they are looked in: beside the app
/// first, then every folder on the `PATH`, then the `bin` folder of a `winget` FFmpeg
/// install.
///
/// Beside the app and the `PATH` keep the order `find_program` already used, so a machine
/// where FFmpeg was already found keeps running the same programs. The `winget` folder is
/// last for the same reason `mpv_installs` puts its installers' folders last.
fn ffmpeg_folders() -> Vec<PathBuf> {
    let mut folders: Vec<PathBuf> = Vec::new();

    if let Some(own_folder) = std::env::current_exe()
        .ok()
        .and_then(|exe| exe.parent().map(Path::to_path_buf))
    {
        folders.push(own_folder);
    }

    if let Some(path) = std::env::var_os("PATH") {
        folders.extend(std::env::split_paths(&path));
    }

    if let Some(root) = std::env::var_os("LOCALAPPDATA") {
        folders.extend(winget_ffmpeg_bins(
            &Path::new(&root).join(r"Microsoft\WinGet\Packages"),
        ));
    }

    folders
}

/// The `bin` folders of the `Gyan.FFmpeg` packages `winget` has installed under
/// `packages`: each package's own `bin` where it has one at its root, and the `bin` of each
/// version folder under it — the layout the package ships, named for its version, which is
/// the part that changes between builds.
///
/// One level of reading each way and nothing walked: a package folder either is the
/// install's root or holds it, and listing the packages folder is the whole of the search.
fn winget_ffmpeg_bins(packages: &Path) -> Vec<PathBuf> {
    let Ok(entries) = std::fs::read_dir(packages) else {
        return Vec::new();
    };

    let mut bins = Vec::new();

    for entry in entries.flatten() {
        let name = entry.file_name().to_string_lossy().to_ascii_lowercase();
        if !name.starts_with("gyan.ffmpeg") {
            continue;
        }

        let package = entry.path();
        bins.push(package.join("bin"));

        if let Ok(versions) = std::fs::read_dir(&package) {
            for version in versions.flatten() {
                if version.path().is_dir() {
                    bins.push(version.path().join("bin"));
                }
            }
        }
    }

    bins
}

/// Every `mpv.exe` this machine has where this app knows to look, in the order it is looked for.
///
/// The installers put `mpv.exe` where neither `Command::new` nor a `PATH` lookup finds it: winget
/// writes `%ProgramFiles%\MPV Player` and SVP 4 ships its own under `%ProgramFiles(x86)%`, so the
/// two folders are looked in after the two places that already worked. Both roots come from the
/// environment rather than from a literal drive, and nothing is walked, read from the registry,
/// or spawned: the installers put the player at a known depth, and starting a program to ask
/// whether a program exists would answer the question with a program (see `find_program`).
pub fn mpv_installs() -> Vec<PathBuf> {
    let own_folder = std::env::current_exe()
        .ok()
        .and_then(|exe| exe.parent().map(Path::to_path_buf));
    let path = std::env::var_os("PATH");
    let program_files = std::env::var_os("ProgramFiles");
    let program_files_x86 = std::env::var_os("ProgramFiles(x86)");

    mpv_installs_in(
        mpv_folders(
            own_folder.as_deref(),
            path.as_deref(),
            program_files.as_deref(),
            program_files_x86.as_deref(),
        ),
        Path::is_file,
    )
}

/// The folders [`mpv_installs`] looks in, in the order it looks: beside the app first, then every
/// folder on the `PATH`, then the two folders the installers write to.
///
/// Beside the app and the `PATH` keep the order `find_program` already used, so a machine where
/// mpv was already found keeps running the same file. The two install folders are the only ones
/// named after an install rather than after a search path, and even they are joined onto
/// whatever their environment root holds.
fn mpv_folders(
    own_folder: Option<&Path>,
    path: Option<&OsStr>,
    program_files: Option<&OsStr>,
    program_files_x86: Option<&OsStr>,
) -> Vec<PathBuf> {
    let mut folders: Vec<PathBuf> = Vec::new();

    if let Some(own_folder) = own_folder {
        folders.push(own_folder.to_path_buf());
    }
    if let Some(path) = path {
        folders.extend(std::env::split_paths(path));
    }

    if let Some(root) = program_files {
        folders.push(Path::new(root).join(r"MPV Player"));
    }
    if let Some(root) = program_files_x86 {
        folders.push(Path::new(root).join(r"SVP 4\mpv64"));
    }

    folders
}

/// The installs among a list of folders: each folder's `mpv.exe`, and only where that is really a
/// file. A folder that names a player it does not hold is not an install.
fn mpv_installs_in(
    folders: impl IntoIterator<Item = PathBuf>,
    exists: impl Fn(&Path) -> bool,
) -> Vec<PathBuf> {
    folders
        .into_iter()
        .map(|folder| folder.join(MPV_NAME))
        .filter(|program| exists(program))
        .collect()
}

/// Which `mpv.exe` to run: the chosen one while it is usable, and the first install otherwise.
///
/// "Usable" is "still a file" rather than "still one of the installs", because the choice is a
/// path the user set and the installs are only this app's defaults: an mpv they point at that is
/// not one of them — a portable copy, a build of their own — is still the one to run, and asking
/// it to be in the list would silently drop their choice. The list is what it falls back to.
///
/// The tray's `MPV` row asks it which install to mark, and a launch asks it what to run.
pub fn resolve_mpv(chosen: Option<&Path>, installs: &[PathBuf]) -> Option<PathBuf> {
    match chosen {
        Some(chosen) if chosen.is_file() => Some(chosen.to_path_buf()),
        _ => installs.first().cloned(),
    }
}

/// Which `ffplay.exe` a launch runs: the chosen one while it is usable, and the first
/// install otherwise, the way [`resolve_mpv`] asks it of mpv.
///
/// The tray's `FFmpeg` row asks it which install to mark, and it is the player half of what
/// [`ffmpeg_named_program`] runs: the other two programs are taken from the chosen folder
/// by name there, so a choice naming any of the three in one folder still runs that
/// folder's player here.
pub fn resolve_ffmpeg(chosen: Option<&Path>, installs: &[PathBuf]) -> Option<PathBuf> {
    if let Some(chosen) = chosen {
        if chosen.is_file() {
            return Some(chosen.to_path_buf());
        }
        if let Some(folder) = ffmpeg_folder_of(chosen) {
            let player = folder.join(FFPLAY_NAME);
            if player.is_file() {
                return Some(player);
            }
        }
    }

    installs.first().cloned()
}

/// The installation a picked FFmpeg program belongs to, as the `ffplay.exe` that stands for
/// it: the picked file where it is one of the three programs and its folder holds all
/// three, and nothing where it is not.
///
/// Any of the three may be the pointer — the folder is what is chosen, and which of its
/// programs the dialog happened to name is the user's accident: a folder picked by its
/// `ffmpeg.exe` is the same install picked by its `ffplay.exe`. All three have to be there
/// for the pick to be taken: a folder holding one program of three is a partial build or a
/// stray copy, and pointing the whole install at it would leave the other two to detection
/// from a different folder — two installs read as one, which is the answer no row can show.
pub fn ffmpeg_installation_of(picked: &Path) -> Option<PathBuf> {
    let name = picked.file_name()?.to_string_lossy().to_ascii_lowercase();
    if !matches!(name.as_str(), FFMPEG_NAME | FFPLAY_NAME | FFPROBE_NAME) {
        return None;
    }

    let folder = picked.parent()?;
    let whole = [FFMPEG_NAME, FFPLAY_NAME, FFPROBE_NAME]
        .iter()
        .all(|program| folder.join(program).is_file());

    whole.then(|| folder.join(FFPLAY_NAME))
}

/// Where a program is, by the name it is installed under — FFmpeg's and f3d's alike: the same two
/// places `Command::new` looks for it, and nothing started to ask.
///
/// Spawning the program to ask whether it exists would be a program started to answer a
/// question about a program, and the `PATH` already holds the answer.
pub(crate) fn find_program(name: &str) -> Option<PathBuf> {
    if ffmpeg_disabled() && (name == FFMPEG_NAME || name == FFPLAY_NAME || name == FFPROBE_NAME) {
        return None;
    }

    let mut folders: Vec<PathBuf> = Vec::new();

    if let Some(own_folder) = std::env::current_exe()
        .ok()
        .and_then(|exe| exe.parent().map(Path::to_path_buf))
    {
        folders.push(own_folder);
    }

    if let Some(path) = std::env::var_os("PATH") {
        folders.extend(std::env::split_paths(&path));
    }

    folders
        .into_iter()
        .map(|folder| folder.join(name))
        .find(|program| program.is_file())
}

/// Where `winget` is, if this machine has one: the alias Windows keeps for it in this user's own
/// `WindowsApps`, then the `PATH` — the same two places a shell finds it in, and nothing spawned to
/// ask (see `find_program`).
///
/// The one question the tray asks before it offers to install anything: no `winget`, no row, and
/// the `Components` rows stay the links they have always been.
pub fn winget() -> Option<PathBuf> {
    let alias = std::env::var_os("LOCALAPPDATA").map(|root| {
        Path::new(&root)
            .join("Microsoft")
            .join("WindowsApps")
            .join("winget.exe")
    });

    alias
        .filter(|program| program.is_file())
        .or_else(|| find_program("winget.exe"))
}

/// The engines this app knows how to install with `winget`, in the order the tray lists them: the
/// video rows that carry a package id, then the engine rows that do.
///
/// A table of what *can* be installed rather than of what *is* missing, because the `Components →
/// Install` rows are addressed by their position in this list: a list that changed with what the
/// machine has would make an id mean one engine when the menu was built and another when it was
/// clicked (see `submenus::install_engine`).
pub fn installable() -> Vec<Row> {
    let mut rows = video();
    rows.extend(engines());
    rows.retain(|row| row.winget.is_some());
    rows
}

/// The package ids `winget` installed during this run, which their rows read as present.
///
/// The engines' own probes answer their first question for the life of the process — the folders
/// LibreOffice, ImageMagick, PeaZip and Calibre install into are looked for once (see
/// `libreoffice_render::available`) — so an engine installed a minute ago would still be answered
/// as missing until the next start, which is the one answer this feature exists to avoid.
static INSTALLED: Lazy<Mutex<HashSet<&'static str>>> = Lazy::new(|| Mutex::new(HashSet::new()));

/// Record that `winget` has just installed the engine its package id belongs to.
pub fn note_installed(id: &'static str) {
    if let Ok(mut installed) = INSTALLED.lock() {
        installed.insert(id);
    }
}

/// Whether this run watched `winget` install the engine behind `id`.
fn installed_by_winget(id: &str) -> bool {
    INSTALLED
        .lock()
        .map(|installed| installed.contains(id))
        .unwrap_or(false)
}

/// Whether a decoder for one compressed video format is registered, asked of the
/// machine once a process and kept (see `ProbedCodec`).
///
/// The input type is what is asked for, because that is the side a decoder is named by: an
/// extension package adds an MFT whose *input* is HEVC, AV1, VP9 or MPEG-2, and what it
/// produces is not this app's business.
fn video_decoder(subtype: &GUID) -> bool {
    let key = ProbedCodec::Video(subtype.data1, subtype.data2, subtype.data3, subtype.data4);
    if let Some(answer) = probed_codec(&key) {
        return answer;
    }

    let answer = enumerate_video_decoder(subtype);
    remember_probed_codec(key, answer);
    answer
}

/// The enumeration itself: what is registered for the format, asked of the machine
/// where the answer the process keeps does not already hold it.
fn enumerate_video_decoder(subtype: &GUID) -> bool {
    if !mf_started() {
        return false;
    }

    let input = MFT_REGISTER_TYPE_INFO {
        guidMajorType: MFMediaType_Video,
        guidSubtype: *subtype,
    };

    let mut activates: *mut Option<IMFActivate> = std::ptr::null_mut();
    let mut count: u32 = 0;

    let enumerated = unsafe {
        MFTEnumEx(
            MFT_CATEGORY_VIDEO_DECODER,
            DECODER_ENUM_FLAGS,
            Some(&input),
            None,
            &mut activates,
            &mut count,
        )
    };

    // The array is the caller's to free whether or not anything was found, and each entry
    // holds a reference until it is dropped.
    unsafe {
        if !activates.is_null() {
            for index in 0..count as usize {
                drop((*activates.add(index)).take());
            }
            CoTaskMemFree(Some(activates as *const std::ffi::c_void));
        }
    }

    enumerated.is_ok() && count > 0
}

/// Whether a decoder for one audio codec is registered, asked of the machine once a
/// process and kept (see `ProbedCodec`).
///
/// The same question as the video one above and asked the same way, of the audio category
/// rather than the video's: an input type of the codec and the machine's own answer, with the
/// activation array freed whether or not anything was found. What it answers for a hover is
/// asked by playing rather than by enumerating (see `video_player::audio_probe`), because a
/// registered decoder is not the whole of whether a file plays.
fn audio_decoder(subtype: &GUID) -> bool {
    let key = ProbedCodec::Audio(subtype.data1, subtype.data2, subtype.data3, subtype.data4);
    if let Some(answer) = probed_codec(&key) {
        return answer;
    }

    let answer = enumerate_audio_decoder(subtype);
    remember_probed_codec(key, answer);
    answer
}

/// The enumeration itself, asked of the machine where the answer the process keeps
/// does not already hold it.
fn enumerate_audio_decoder(subtype: &GUID) -> bool {
    if !mf_started() {
        return false;
    }

    let input = MFT_REGISTER_TYPE_INFO {
        guidMajorType: MFMediaType_Audio,
        guidSubtype: *subtype,
    };

    let mut activates: *mut Option<IMFActivate> = std::ptr::null_mut();
    let mut count: u32 = 0;

    let enumerated = unsafe {
        MFTEnumEx(
            MFT_CATEGORY_AUDIO_DECODER,
            DECODER_ENUM_FLAGS,
            Some(&input),
            None,
            &mut activates,
            &mut count,
        )
    };

    unsafe {
        if !activates.is_null() {
            for index in 0..count as usize {
                drop((*activates.add(index)).take());
            }
            CoTaskMemFree(Some(activates as *const std::ffi::c_void));
        }
    }

    enumerated.is_ok() && count > 0
}

/// Whether a WIC codec claims one of `mime_types`, asked of the machine once a
/// process and kept (see `ProbedCodec`).
///
/// A codec extension announces itself as a component of the imaging factory rather than as
/// a file, so this is "is a decoder for this kind of picture installed" asked of the place
/// it is installed to. Nothing is decoded and no picture is needed: what is listed is what
/// a `.heic` would be opened by.
fn image_codec(mime_types: &'static [&'static str]) -> bool {
    let key = ProbedCodec::Image(mime_types.first().copied().unwrap_or(""));
    if let Some(answer) = probed_codec(&key) {
        return answer;
    }

    let answer =
        any_image_component(|info| mime_types.iter().any(|mime| component_reports(info, mime)));
    remember_probed_codec(key, answer);
    answer
}

/// Whether a WIC codec claims one of `extensions`, asked the way the MIME question above is and
/// kept the same way.
///
/// It is a second question rather than a second list of MIME types because the Raw Image
/// Extension does not name a raw by its MIME type alone: what it answers with is the file
/// extensions it decodes, one decoder covering every camera's own container. Asking it that way
/// answers for a machine with the extension installed and for one without, and asks nothing of
/// any file.
fn image_codec_extension(extensions: &'static [&'static str]) -> bool {
    let key = ProbedCodec::ImageExtensions(extensions.first().copied().unwrap_or(""));
    if let Some(answer) = probed_codec(&key) {
        return answer;
    }

    let answer = any_image_component(|info| component_claims_any(info, extensions));
    remember_probed_codec(key, answer);
    answer
}

/// The walk of the imaging factory's components itself, asking each one whether it is the codec
/// that was asked for, and stopping at the first that is.
///
/// It is the walk the MIME question and the file-extension question share: what they disagree
/// about is which field of a component answers, not how the components are listed.
fn any_image_component(claims: impl Fn(&IWICBitmapCodecInfo) -> bool) -> bool {
    // The imaging factory is a COM object, so the thread asking for it has to be in an
    // apartment. This is asked here rather than left to whichever probe ran first: the
    // three groups are three calls, and a caller is free to ask for this one alone.
    initialize_apartment();

    let Some(factory) = crate::readers::wic_image::factory() else {
        return false;
    };

    let Ok(components) = (unsafe {
        factory
            .CreateComponentEnumerator(WICDecoder.0 as u32, WICComponentEnumerateDefault.0 as u32)
    }) else {
        return false;
    };

    let mut batch: [Option<IUnknown>; 8] = std::array::from_fn(|_| None);

    loop {
        let mut fetched: u32 = 0;
        let result = unsafe { components.Next(&mut batch, Some(&mut fetched)) };

        if result.is_err() || fetched == 0 {
            return false;
        }

        for entry in batch.iter().take(fetched as usize).flatten() {
            let Ok(info) = entry.cast::<IWICBitmapCodecInfo>() else {
                continue;
            };

            if claims(&info) {
                return true;
            }
        }

        // `S_FALSE` is the last batch there is.
        if result == windows::Win32::Foundation::S_FALSE {
            return false;
        }
    }
}

/// Whether one component's own MIME types include `mime`.
fn component_reports(info: &IWICBitmapCodecInfo, mime: &str) -> bool {
    let mut buffer = [0u16; 256];
    let mut written: u32 = 0;

    if unsafe { info.GetMimeTypes(&mut buffer, &mut written) }.is_err() {
        return false;
    }

    reported_list(&buffer, written)
        .iter()
        .any(|entry| entry.eq_ignore_ascii_case(mime))
}

/// Whether one component's own file extensions include any of `extensions`, dot and all or
/// neither — the Raw Image Extension writes them as `.nef,.cr3,…` while the question here is
/// asked with the bare name a file is called by. The list is read once per component rather than
/// once per name, since a raw is asked about by every name its cameras write.
fn component_claims_any(info: &IWICBitmapCodecInfo, extensions: &[&str]) -> bool {
    let mut buffer = [0u16; 1024];
    let mut written: u32 = 0;

    if unsafe { info.GetFileExtensions(&mut buffer, &mut written) }.is_err() {
        return false;
    }

    let reported = reported_list(&buffer, written);

    reported.iter().any(|entry| {
        let entry = entry.trim_start_matches('.');
        extensions
            .iter()
            .any(|extension| entry.eq_ignore_ascii_case(extension))
    })
}

/// The entries one component reported, out of the buffer it wrote them into: one comma-separated
/// list whose end is the terminator the codec wrote.
///
/// A component reports what it claims as one comma-separated list — the HEIF extension answers
/// with `image/heic,image/heif,image/avci,…` and a JPEG one with `image/jpeg,image/jpe,image/jpg`
/// — so a match is against a whole entry rather than against the string. The comparison is
/// case-insensitive because the names are not written the same way twice: the JPEG XL codec
/// reports `image/JXL`.
fn reported_list(buffer: &[u16], written: u32) -> Vec<String> {
    let end = buffer
        .iter()
        .position(|unit| *unit == 0)
        .unwrap_or(buffer.len())
        .min(written as usize);

    String::from_utf16_lossy(&buffer[..end])
        .split(',')
        .map(|entry| entry.trim().to_string())
        .collect()
}

/// Whether an application that answers to `prog_id` is registered, which is the same
/// question the render tier asks before it drives one — and, unlike asking for an engine,
/// it does not start one.
///
/// It is asked about the Office applications by the tray's menu and by the question that
/// decides where a document's page comes from: one whose own application is here is drawn
/// by it, and one whose application is missing is drawn by the render engine beside it
/// (see `office_formats::app_installed`).
pub(crate) fn prog_id_installed(prog_id: &str) -> bool {
    let wide: Vec<u16> = prog_id.encode_utf16().chain(std::iter::once(0)).collect();

    unsafe { CLSIDFromProgID(windows::core::PCWSTR(wide.as_ptr())).is_ok() }
}

/// Whether a WinRT class is registered on this machine.
fn winrt_class_registered(class: &str) -> bool {
    let wide: Vec<u16> = class.encode_utf16().chain(std::iter::once(0)).collect();

    unsafe {
        let mut key = HKEY::default();
        if RegOpenKeyExW(
            HKEY_LOCAL_MACHINE,
            windows::core::PCWSTR(wide.as_ptr()),
            0,
            KEY_READ,
            &mut key,
        )
        .is_err()
        {
            return false;
        }

        let _ = RegCloseKey(key);
    }

    true
}

/// The media stack, started once for the process or never.
static MEDIA_FOUNDATION: OnceLock<bool> = OnceLock::new();

/// Whether FFmpeg is installed, kept between hovers and cleared by [`refresh`]: the answer and
/// the `ffmpeg_path` it was asked under, so a picked folder re-asks rather than answering
/// for the folder it replaced.
static FFPLAY: Lazy<Mutex<Option<(String, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Whether FFmpeg's probe is installed, kept and cleared the way the player's own answer is.
static FFPROBE: Lazy<Mutex<Option<(String, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Whether mpv is installed, kept between hovers and cleared by [`refresh`].
static MPV: Lazy<Mutex<Option<(String, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Whether both of FFmpeg's programs a sound's loudness needs are here — the meter that measures it
/// and the player that applies it — kept the way the player's own answer is and cleared by the
/// same [`refresh`].
static NORMALIZE: Lazy<Mutex<Option<(String, bool)>>> = Lazy::new(|| Mutex::new(None));

/// One answer the machine's own media stack has been asked for, named by what was
/// asked of it: the decoder registered for one video or audio format, or the picture
/// codec that claims one of the MIME types a picture format is asked about.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum ProbedCodec {
    /// A video decoder, named by the format it decodes.
    Video(u32, u16, u16, [u8; 8]),
    /// An audio decoder, named the same way.
    Audio(u32, u16, u16, [u8; 8]),
    /// A picture codec, named by the first of the MIME types it is asked about — the
    /// one each set asked of it begins with, and the one no other set does.
    Image(&'static str),
    /// A picture codec asked about by the file extensions it claims, named by the first of
    /// them for the same reason — kept apart from the MIME answer above, since the two are
    /// two questions about the same component.
    ImageExtensions(&'static str),
}

/// The answers the machine's media stack has already given, for the rest of the
/// process: the decoders and the picture codecs, each of which is an enumeration of
/// everything the machine has registered — the expensive answer, and the one a menu
/// that is opened often is not asked again (see `ProbedCodec` for what is named by
/// what).
static PROBED_CODECS: Lazy<Mutex<HashMap<ProbedCodec, bool>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// An answer already asked for, from the ones the process keeps.
fn probed_codec(key: &ProbedCodec) -> Option<bool> {
    PROBED_CODECS
        .lock()
        .ok()
        .and_then(|probes| probes.get(key).copied())
}

/// An answer kept, so that the next time it is asked it is not asked of the machine
/// again.
fn remember_probed_codec(key: ProbedCodec, answer: bool) {
    if let Ok(mut probes) = PROBED_CODECS.lock() {
        probes.insert(key, answer);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The rows an install is offered for are the engines this app runs and nothing else: a Store
    /// codec has no package id, one engine is not listed twice, and every row that carries an id
    /// carries the page its download link opens — the two roads are the same table's.
    #[test]
    fn the_installable_rows_are_the_engines_and_no_store_codec() {
        let rows = installable();

        assert_eq!(
            rows.iter().map(|row| row.name).collect::<Vec<_>>(),
            [
                "MPV",
                "FFmpeg (ffplay)",
                "LibreOffice",
                "WordCraft",
                "GridCraft",
                "DeckCraft",
                "ImageMagick",
                "PeaZip",
                "Calibre",
                "f3d",
            ],
            "one row per engine, in the order the `Components` groups list them"
        );

        for row in &rows {
            assert!(row.winget.is_some(), "{} offers no package", row.name);
            assert!(row.link.is_some(), "{} offers no page beside it", row.name);
        }

        let mut ids: Vec<&str> = rows.iter().filter_map(|row| row.winget).collect();
        ids.sort_unstable();
        ids.dedup();
        assert_eq!(ids.len(), rows.len(), "no engine is installed twice");

        // A Store codec is a package the Store installs, which is what this app cannot do: the
        // rows that carry a page and no id are exactly those.
        assert!(
            video()
                .iter()
                .filter(|row| row.winget.is_none())
                .any(|row| row
                    .link
                    .is_some_and(|link| link.contains("apps.microsoft.com"))),
            "the Store's codec rows are still rows no install is offered for"
        );
    }

    /// The picture group is the whole of what the README says a still leans on: every row is a
    /// Store extension the app cannot install itself, so a row a machine is missing has the page
    /// it is installed from — the camera raws and WebP included, optional as they are.
    #[test]
    fn every_picture_row_a_machine_is_missing_offers_its_page() {
        let rows = images();

        for row in &rows {
            assert!(row.winget.is_none(), "{} is no engine", row.name);
            assert!(
                row.available || row.link.is_some(),
                "{} is missing with nowhere to get it from",
                row.name
            );
        }

        assert!(
            rows.iter()
                .any(|row| row.name.starts_with("Camera Raw") && row.link == Some(RAW_PAGE)),
            "the camera raws are one row, and it opens the Raw Image Extension's page"
        );
        assert!(
            rows.iter()
                .any(|row| row.name == "WebP" && row.link == Some(WEBP_PAGE)),
            "the WebP row asks the machine and opens its own extension's page"
        );
    }

    /// Every engine the app can install is named by the table whatever door put it there, and
    /// nothing else is: the ids are what `winget` is run with, so a new engine can be given a row
    /// and forgotten by one of the two doors only if it is missing here.
    #[test]
    fn every_engine_the_app_can_install_is_named_by_the_table() {
        let mut ids: Vec<&str> = installable().iter().filter_map(|row| row.winget).collect();
        ids.sort_unstable();

        assert_eq!(
            ids,
            [
                "ArtCraft.DeckCraft",
                "ArtCraft.GridCraft",
                "ArtCraft.WordCraft",
                "Giorgiotani.Peazip",
                "Gyan.FFmpeg",
                "ImageMagick.ImageMagick",
                "TheDocumentFoundation.LibreOffice",
                "calibre.calibre",
                "f3d-app.f3d",
                "shinchiro.mpv",
            ],
            "the engines installed are the eight, by package id"
        );
    }

    /// The order is the promise: beside the app, then every folder on the `PATH`, then the two
    /// install folders — each contributing exactly its own `mpv.exe`. Beside the app and the
    /// `PATH` come first so a machine where mpv was already found runs the same file.
    #[test]
    fn the_candidates_are_beside_the_app_then_the_path_then_the_installs() {
        let candidates = mpv_installs_in(
            mpv_folders(
                Some(Path::new("beside-the-app")),
                Some(OsStr::new(r"first-path-folder;second-path-folder")),
                Some(OsStr::new("stand-in-program-files")),
                Some(OsStr::new("stand-in-program-files-x86")),
            ),
            |_| true,
        );

        assert_eq!(
            candidates,
            vec![
                PathBuf::from("beside-the-app").join(MPV_NAME),
                PathBuf::from("first-path-folder").join(MPV_NAME),
                PathBuf::from("second-path-folder").join(MPV_NAME),
                PathBuf::from("stand-in-program-files")
                    .join(r"MPV Player")
                    .join(MPV_NAME),
                PathBuf::from("stand-in-program-files-x86")
                    .join(r"SVP 4\mpv64")
                    .join(MPV_NAME),
            ],
            "the candidates are built in the promised order"
        );
    }

    /// The install folders follow whichever roots the environment gives, with only the install's
    /// own folder joined on: a machine whose `Program Files` is somewhere unusual is found too.
    #[test]
    fn the_install_folders_follow_the_environment_they_are_given() {
        let folders = mpv_folders(
            None,
            None,
            Some(OsStr::new("a-root")),
            Some(OsStr::new("b-root")),
        );

        assert_eq!(
            folders,
            vec![
                PathBuf::from("a-root").join(r"MPV Player"),
                PathBuf::from("b-root").join(r"SVP 4\mpv64"),
            ],
            "the install's own folder is joined onto the environment's root"
        );
    }

    /// Whichever folder a candidate comes from, only the ones really holding `mpv.exe` are
    /// installs: the question is asked of each candidate, and a folder that names a player it does
    /// not hold is left out.
    #[test]
    fn only_folders_that_really_hold_mpv_are_installs() {
        let folders = [
            PathBuf::from("empty"),
            PathBuf::from("has-mpv"),
            PathBuf::from("also-empty"),
        ];

        let installs = mpv_installs_in(folders, |program| {
            program.parent() == Some(Path::new("has-mpv"))
        });

        assert_eq!(
            installs,
            vec![PathBuf::from("has-mpv").join(MPV_NAME)],
            "only the folder that holds mpv counts"
        );
    }

    /// The choice is kept while the file it names is still there, whether or not it is one of this
    /// app's installs: the user's path is the one to run. This test's own executable stands in for
    /// a chosen mpv so the answer does not depend on mpv being on the machine.
    #[test]
    fn a_chosen_that_is_still_a_file_is_the_one_used() {
        let chosen = std::env::current_exe().expect("this test's own executable");
        let installs = vec![PathBuf::from("an-install")];

        assert_eq!(
            resolve_mpv(Some(&chosen), &installs),
            Some(chosen),
            "a chosen path that is still a file wins over the installs"
        );
    }

    /// A chosen path that has gone is not fatal: the first install in the order is used instead.
    #[test]
    fn a_chosen_that_is_gone_falls_back_to_the_first_install() {
        let chosen = std::env::temp_dir().join(format!(
            "rust-hover-preview-mpv-that-is-gone-{}",
            std::process::id()
        ));
        let installs = vec![PathBuf::from("first"), PathBuf::from("second")];

        assert!(
            !chosen.is_file(),
            "the chosen path is one that is not there"
        );
        assert_eq!(
            resolve_mpv(Some(&chosen), &installs),
            Some(PathBuf::from("first")),
            "the first install is used where the chosen path has gone"
        );
    }

    /// With nothing chosen the first install is used, and with nothing installed there is nothing
    /// to run — whether or not a path was chosen.
    #[test]
    fn no_choice_uses_the_first_install_and_no_installs_use_nothing() {
        let installs = vec![PathBuf::from("first"), PathBuf::from("second")];

        assert_eq!(resolve_mpv(None, &installs), Some(PathBuf::from("first")));
        assert_eq!(resolve_mpv(None, &[]), None);
        assert_eq!(
            resolve_mpv(Some(Path::new("a-path-that-is-not-there")), &[]),
            None,
            "a chosen path that has gone with nothing installed is nothing to run"
        );
    }

    /// A folder holding all three of FFmpeg's programs is an installation whichever of the
    /// three was picked in it, and what stands for it is its `ffplay.exe`; a folder short a
    /// program, or a pick that is none of the three, is not one.
    #[test]
    fn a_picked_ffmpeg_program_stands_for_its_whole_folder() {
        let root = std::env::temp_dir().join(format!(
            "rust-hover-preview-ffmpeg-pick-{}",
            std::process::id()
        ));
        let whole = root.join("whole");
        let partial = root.join("partial");
        std::fs::create_dir_all(&whole).expect("a whole folder");
        std::fs::create_dir_all(&partial).expect("a partial folder");
        for program in [FFMPEG_NAME, FFPLAY_NAME, FFPROBE_NAME] {
            std::fs::write(whole.join(program), b"").expect("a program");
        }
        std::fs::write(partial.join(FFPROBE_NAME), b"").expect("a program");

        for pointer in [FFMPEG_NAME, FFPLAY_NAME, FFPROBE_NAME] {
            assert_eq!(
                ffmpeg_installation_of(&whole.join(pointer)),
                Some(whole.join(FFPLAY_NAME)),
                "{pointer} picked in a whole folder stands for the folder's player"
            );
        }
        assert_eq!(
            ffmpeg_installation_of(&partial.join(FFPROBE_NAME)),
            None,
            "a folder holding the probe alone is not an installation to point at"
        );
        assert_eq!(
            ffmpeg_installation_of(&whole.join("something-else.exe")),
            None,
            "and a pick that is none of the three programs is not one either"
        );

        // The folder a launch takes its programs from, per program: the picked folder's own
        // where it holds the program, detection where it does not — which is how the probe in
        // a partial folder still answers while the player comes from what is installed.
        assert_eq!(
            ffmpeg_named_program(Some(&whole.join(FFMPEG_NAME)), FFPROBE_NAME),
            Some(whole.join(FFPROBE_NAME)),
            "the meter picked, the probe beside it is the one run"
        );
        assert_ne!(
            ffmpeg_named_program(Some(&partial.join(FFPROBE_NAME)), FFPLAY_NAME),
            Some(partial.join(FFPLAY_NAME)),
            "a folder with no player in it lends none: detection answers instead"
        );

        let _ = std::fs::remove_dir_all(&root);
    }

    /// The `winget` FFmpeg packages under a packages folder: each version folder's `bin` is
    /// a candidate, another package's folder is not, and a packages folder that is not there
    /// is nothing.
    #[test]
    fn the_winget_ffmpeg_bins_are_the_version_folders_bin() {
        let root = std::env::temp_dir().join(format!(
            "rust-hover-preview-winget-packages-{}",
            std::process::id()
        ));
        let bin = root
            .join("Gyan.FFmpeg_Microsoft.Winget.Source_8wekyb3d8bbwe")
            .join("ffmpeg-7.1-full_build")
            .join("bin");
        std::fs::create_dir_all(&bin).expect("a package bin folder");
        std::fs::create_dir_all(root.join("SomeOther.Package_1.0").join("bin"))
            .expect("another package");

        let bins = winget_ffmpeg_bins(&root);

        assert!(
            bins.contains(&bin),
            "the FFmpeg package's version bin is among the candidates: {bins:?}"
        );
        assert!(
            bins.iter()
                .all(
                    |candidate| candidate
                        .strip_prefix(&root)
                        .ok()
                        .is_some_and(|relative| relative.components().next().is_some_and(
                            |first| first
                                .as_os_str()
                                .to_string_lossy()
                                .starts_with("Gyan.FFmpeg")
                        ))
                ),
            "and nothing from another package is: {bins:?}"
        );
        assert!(
            winget_ffmpeg_bins(&root.join("not-there")).is_empty(),
            "a packages folder that is not there has no candidates"
        );

        let _ = std::fs::remove_dir_all(&root);
    }

    /// Which `ffplay.exe` a launch runs: the chosen folder's player where the choice names
    /// one of the three there, the first install where the choice has gone, and nothing
    /// where neither is there — the way `resolve_mpv` answers for mpv.
    #[test]
    fn a_chosen_ffmpeg_folder_is_the_player_used() {
        let chosen = std::env::current_exe().expect("this test's own executable");
        let installs = vec![PathBuf::from("first"), PathBuf::from("second")];

        assert_eq!(
            resolve_ffmpeg(Some(&chosen), &installs),
            Some(chosen.clone()),
            "a chosen player that is still a file wins over the installs"
        );
        assert_eq!(
            resolve_ffmpeg(None, &installs),
            Some(PathBuf::from("first")),
            "no choice uses the first install"
        );
        assert_eq!(
            resolve_ffmpeg(Some(Path::new("a-path-that-is-not-there")), &[]),
            None,
            "and a gone choice with no installs is nothing to run"
        );
    }

    #[test]
    fn ffmpeg_disabled_flag_detection() {
        std::env::remove_var("RHP_DISABLE_FFMPEG");
        std::env::remove_var("DISABLE_FFMPEG");
        assert!(!ffmpeg_disabled());

        std::env::set_var("RHP_DISABLE_FFMPEG", "1");
        assert!(ffmpeg_disabled());
        std::env::remove_var("RHP_DISABLE_FFMPEG");

        std::env::set_var("DISABLE_FFMPEG", "true");
        assert!(ffmpeg_disabled());
        std::env::remove_var("DISABLE_FFMPEG");

        std::env::set_var("RHP_DISABLE_FFMPEG", "0");
        assert!(!ffmpeg_disabled());
        std::env::remove_var("RHP_DISABLE_FFMPEG");
    }
}
