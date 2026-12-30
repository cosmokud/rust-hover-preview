//! Machine capability probes behind the tray `Components` rows and preview routing.
//!
//! CACHING:
//! - Process-lifetime, never cleared by [`refresh`]: `MEDIA_FOUNDATION` (`MFStartup` result) and
//!   `PROBED_CODECS` (WIC/MFT decoder enumerations; a codec extension installed while the app
//!   runs reads installed only after a restart).
//! - Keyed by configured path, cleared by [`refresh`]: `FFPLAY`, `FFPROBE`, `MPV`, `NORMALIZE`.
//! - Per-call registry reads: `prog_id_installed` (Office apps; asked per hover through
//!   `src/formats/office_formats.rs::app_installed`) and `winrt_class_registered` (PDF engine).
//! - `INSTALLED` (`note_installed`): winget package ids completed this run; never cleared.
//!
//! CONTRACT: nothing in this module spawns a process. Presence checks are registry reads
//! (`CLSIDFromProgID`, HKLM `ActivatableClassId`), `MFTEnumEx` / WIC enumeration, the WebView2
//! loader version query (`src/engines/webview_preview/api.rs::runtime_version`) and `is_file`
//! checks in known folders (`find_program`, `winget`). Starting a program to ask whether it
//! exists is rejected (see `find_program`).
//! XREF: callers `src/shell/tray/submenus.rs::append_codecs_menu`,
//! `src/config/config/setting_types.rs::VideoEngine::installed`,
//! `src/formats/routing/readers.rs::readers_for`.
//! FFmpeg switch: truthy `RHP_DISABLE_FFMPEG` / `DISABLE_FFMPEG` makes every FFmpeg probe false
//! (see `ffmpeg_disabled`); mpv is unaffected.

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

/// FFmpeg player executable name (`ffplay.exe`); player half of the FFmpeg probes.
/// GOTCHA: builds can ship `ffprobe.exe`/`ffmpeg.exe` without `ffplay.exe`; file-content questions
/// are gated on [`ffprobe_available`] instead (see `src/ui/preview_window/audio_engine.rs::ffprobe_audio_track`).
const FFPLAY_NAME: &str = "ffplay.exe";

/// FFmpeg probe executable name (`ffprobe.exe`); answers file-content questions (sound card
/// facts in `src/ui/preview_window/audio_engine.rs::ffprobe_audio_track`, video header in
/// `src/ui/preview_window/video_probe.rs::probe_video_header`).
/// CONTRACT: gated by [`ffprobe_available`], independent of `ffplay.exe` presence.
const FFPROBE_NAME: &str = "ffprobe.exe";

/// FFmpeg meter executable name (`ffmpeg.exe`): loudness measurement (`ebur128` pass in
/// `src/ui/preview_window/audio_engine.rs::measure_audio_loudness`), subtitle extraction and
/// cropdetect. Normalization requires this name and `FFPLAY_NAME` (see `normalize_available`).
const FFMPEG_NAME: &str = "ffmpeg.exe";

/// mpv executable name (`mpv.exe`); the only file looked for per install (see `mpv_installs`).
/// mpv is a standalone install, not part of FFmpeg's trio.
const MPV_NAME: &str = "mpv.exe";

/// HKLM `ActivatableClassId` key path for WinRT `Windows.Data.Pdf.PdfDocument`.
/// `winrt_class_registered` checks this key exists; the class itself activates only from a stream
/// (`PdfDocument::LoadFromStreamAsync`, `src/readers/pdf_preview.rs::open_document`), so the key
/// check is the cheapest presence probe.
const PDF_ENGINE_CLASS: &str =
    r"SOFTWARE\Microsoft\WindowsRuntime\ActivatableClassId\Windows.Data.Pdf.PdfDocument";

/// HEIF MIME claims (`image/heic`, `image/heif`); `AVIF_MIME_TYPES`, `JXL_MIME_TYPES` and
/// `WEBP_MIME_TYPES` beside it are the same kind of claim for their formats (`image_codec`).
/// GOTCHA: `ProbedCodec::Image` keys only on the first entry of each set; keep first entries unique.
const HEIF_MIME_TYPES: &[&str] = &["image/heic", "image/heif"];
const AVIF_MIME_TYPES: &[&str] = &["image/avif"];
const JXL_MIME_TYPES: &[&str] = &["image/jxl"];
const WEBP_MIME_TYPES: &[&str] = &["image/webp"];

/// Camera-raw extensions probed against the Raw Image Extension (`image_codec_extension`).
/// Fixed sorted list, not read from config: every raw in
/// `src/formats/lists/built_ins.rs::DEFAULT_IMAGE_EXTENSIONS` plus `mdc` (default `[magick]` only).
const RAW_EXTENSIONS: &[&str] = &[
    "3fr", "ari", "arq", "arw", "cr2", "cr3", "crw", "dcr", "dng", "erf", "fff", "iiq", "k25",
    "kdc", "mdc", "mef", "mos", "mrw", "nef", "nrw", "orf", "pef", "raf", "raw", "rw2", "rwl",
    "sr2", "srf", "srw", "x3f",
];

/// Whether `path`'s extension (ASCII case-insensitive) is in `RAW_EXTENSIONS`; name-only, no read.
/// Callers: `src/ui/preview_window/load.rs::picture_from_codec` rejects an all-black raw decode
/// (`src/formats/metadata.rs::is_black`) so the next reader gets its turn;
/// `src/formats/magick_formats.rs::codec_frame_is_a_thumbnail`;
/// `src/readers/raw_preview.rs::{developed_preview, dimensions}`.
/// CONTRACT: same list `images()` asks the Raw Image Extension about.
pub(crate) fn is_raw_extension(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| extension.to_ascii_lowercase())
        .is_some_and(|extension| RAW_EXTENSIONS.contains(&extension.as_str()))
}

/// MFT enum flags for decoder probes: sync + async + hardware + local MFTs.
/// Omits `MFT_ENUM_FLAG_TRANSCODE_ONLY` (transcoders are not playback decoders),
/// `MFT_ENUM_FLAG_FIELDOFUSE` (field-of-use/DRM-restricted) and sort/untrusted flags.
const DECODER_ENUM_FLAGS: MFT_ENUM_FLAG = MFT_ENUM_FLAG(
    MFT_ENUM_FLAG_SYNCMFT.0
        | MFT_ENUM_FLAG_ASYNCMFT.0
        | MFT_ENUM_FLAG_HARDWARE.0
        | MFT_ENUM_FLAG_LOCALMFT.0,
);

/// Install pages for missing components, opened when a `Components` row is picked
/// (`src/shell/tray/submenus.rs::open_codec_page`: confirm dialog, then `open_link`).
/// CONTRACT: URLs match the README's download links; `apps.microsoft.com` entries are Microsoft
/// Store pages opened in the user's browser.
const FFMPEG_PAGE: &str = "https://ffmpeg.org/download.html";
/// mpv installation page (README's link): lists third-party Windows builds because mpv ships no
/// official Windows installer.
const MPV_PAGE: &str = "https://mpv.io/installation/";
const MPEG2_PAGE: &str = "https://apps.microsoft.com/detail/9N95Q1ZZPMH4";
const HEVC_PAGE: &str = "https://apps.microsoft.com/detail/9N4WGH0Z6VHQ";
const VP9_PAGE: &str = "https://apps.microsoft.com/detail/9N4D0MSMP0PT";
const AV1_PAGE: &str = "https://apps.microsoft.com/detail/9MVZQVXJBQ9V";
/// Web Media Extensions (Store): one package carrying the Ogg family, Theora (video) plus Vorbis
/// and Opus (audio); linked by both the Theora and Vorbis & Opus rows.
const THEORA_PAGE: &str = "https://apps.microsoft.com/detail/9N5TDP8VCMHS";
const HEIF_PAGE: &str = "https://apps.microsoft.com/detail/9PMMSR1CGPWG";
const JXL_PAGE: &str = "https://apps.microsoft.com/detail/9MZPRTH5C0TB";
const WEBP_PAGE: &str = "https://apps.microsoft.com/detail/9PG2DK419DRG";
/// Raw Image Extension (Store): decodes every camera raw in `RAW_EXTENSIONS`.
const RAW_PAGE: &str = "https://apps.microsoft.com/detail/9NCTDW2W1BH8";
const LIBREOFFICE_PAGE: &str = "https://www.libreoffice.org/download/";
const WORDCRAFT_PAGE: &str = "https://getartcraft.com/apps/wordcraft";
const GRID_CRAFT_PAGE: &str = "https://getartcraft.com/apps/gridcraft";
const DECK_CRAFT_PAGE: &str = "https://getartcraft.com/apps/deckcraft";
const IMAGEMAGICK_PAGE: &str = "https://imagemagick.org/download/";
const PEAZIP_PAGE: &str = "https://peazip.github.io/peazip-64bit.html";
const CALIBRE_PAGE: &str = "https://calibre-ebook.com/download_windows";
/// f3d GitHub releases page (README's download link; no separate download page).
const F3D_PAGE: &str = "https://github.com/f3d-app/f3d/releases";

/// `winget` package ids for engines this app can install, paired with the install pages.
/// CONTRACT: only engines with an id appear in `installable()` / `Components -> Install`
/// (`src/shell/tray/submenus.rs::append_install_menu`); Store codecs and Windows components use
/// `None` and stay page-only rows.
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

/// One row of the tray `Components` submenu: label, availability on this machine and install
/// sources. Built fresh by `video`/`audio`/`images`/`engines` on each menu build.
pub struct Row {
    pub name: &'static str,
    pub available: bool,
    /// Install page for a missing component, opened in the browser when the row is picked
    /// (`src/shell/tray/submenus.rs::open_codec_page`).
    /// CONTRACT: `None` = Windows component or non-downloadable app (row greyed, unpickable while
    /// missing). For two-package picture formats (HEIF, AVIF) holds whichever package is missing.
    pub link: Option<&'static str>,
    /// `winget` package id; `Some` = installable via `Components -> Install`
    /// (`src/shell/tray/submenus.rs::append_install_menu` lists only rows with `winget` set and
    /// `!available`). `None` for Store extensions and Windows-shipped components.
    pub winget: Option<&'static str>,
}

/// Rows for the tray `Components` video group.
/// ORDER: engine rows first (MPV, FFmpeg (ffplay), Windows Media Foundation), then codecs:
/// built-in H.264 and MPEG-4/WMV (`link: None`), then the five Microsoft Store extension rows
/// MPEG-2, HEVC, VP9, AV1, Theora/Ogg with one page each.
/// INVARIANT: MPV precedes FFmpeg because `Best` prefers mpv when installed
/// (`src/ui/preview_window/video_hw.rs::VIDEO_ENGINES`, `resolve_video_engine`).
pub fn video() -> Vec<Row> {
    vec![
        // INVARIANT: mpv precedes FFmpeg because `Best` prefers mpv when installed (see
        // `src/ui/preview_window/video_hw.rs::VIDEO_ENGINES`). Standalone install; page is its
        // installation page (`MPV_PAGE`).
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
        // One row for both: Windows' MPEG-4 Part 2 decoder also plays DivX/Xvid; passes if either
        // `MFVideoFormat_MP4V` or `MFVideoFormat_WMV3` has a decoder, and both are built into Windows 11.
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

/// Rows for the tray `Components` audio group.
/// ORDER: engine rows first (FFmpeg (ffplay) with `FFMPEG_WINGET`, Windows Media Foundation),
/// then decoder rows: MP3, AAC/M4A, WMA, FLAC, ALAC, Vorbis & Opus (Ogg), Dolby Digital (AC-3), DTS.
/// CONTRACT: rows OR their MF decoder probes (`AAC || ADTS`, `WMA V8 || V9 || Lossless`,
/// `Vorbis || Opus`); only the Vorbis & Opus row links a Store page (`THEORA_PAGE`), and the
/// FFmpeg row is the only winget-installable audio row. Rows cover common codecs, not every
/// `[audio]` extension; available decoders vary by OS build (README: Windows 11 24H2 dropped
/// AC-3/E-AC-3).
/// Playback: `src/ui/preview_window/audio_engine.rs::probe_audio_track_briefly` tries Media
/// Foundation (`src/readers/video_player.rs::audio_probe`, `Player::Native`) first, then FFmpeg's
/// ffprobe/ffplay (`ffprobe_audio_track`, `Player::Ffmpeg`).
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
        // One row for both AAC spellings: `MFAudioFormat_AAC` (`.m4a`/MP4) and `MFAudioFormat_ADTS`
        // (raw `.aac` stream); available if either decoder is registered.
        Row {
            name: "AAC / M4A",
            available: audio_decoder(&MFAudioFormat_AAC) || audio_decoder(&MFAudioFormat_ADTS),
            link: None,
            winget: None,
        },
        // One row for the WMA family: V8, V9 and Lossless decoders; available if any is registered.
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
        // Ogg-family audio: available if Vorbis or Opus decoder is registered. Web Media Extensions
        // carries this family beside Theora (see `THEORA_PAGE`).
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

/// Rows for the tray `Components` picture group (formats needing a Windows codec extension).
/// CONTRACT:
/// - HEIF (HEIC): `image_codec(HEIF_MIME_TYPES) && video_decoder(HEVC)`; link HEIF page when the
///   container is missing, else HEVC page.
/// - AVIF: `image_codec(AVIF_MIME_TYPES) || (image_codec(HEIF_MIME_TYPES) && video_decoder(AV1))`;
///   link HEIF page when the container is missing, else AV1 page.
/// - JPEG XL: `image_codec(JXL_MIME_TYPES)`; WebP: `image_codec(WEBP_MIME_TYPES)`; Camera Raw:
///   `image_codec_extension(RAW_EXTENSIONS)`.
///
/// WHY WebP and Camera Raw rows exist though both are optional per README: a row is a fact about
/// the machine; bundled libwebp decodes still WebP (`src/readers/webp_image.rs`) and ImageMagick
/// develops raws (`src/engines/imagemagick_render.rs::available`) when the extension is absent.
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
            // Two packages (HEIF container + HEVC decoder); a row opens one page, so offer the missing
            // one: HEIF page when `heif` is false, else HEVC page.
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
            // Same two-package rule with AV1 as the codec package; a direct `image/avif` claim satisfies
            // availability without `heif`.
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
        // Optional per README: bundled libwebp decodes still WebP (`src/readers/webp_image.rs`) and
        // plays animated WebP, but the row reports only what Windows has (`image_codec`). Missing row
        // offers the WebP Image Extension page (`WEBP_PAGE`).
        Row {
            name: "WebP",
            available: webp,
            link: Some(WEBP_PAGE),
            winget: None,
        },
        // One row for all camera raws (one Raw Image Extension package decodes them all,
        // `RAW_EXTENSIONS`). Optional per README: ImageMagick develops a raw when the extension is
        // absent (`src/engines/imagemagick_render.rs::available`); missing row offers `RAW_PAGE`.
        Row {
            name: "Camera Raw (3FR\u{2013}X3F)",
            available: raw,
            link: Some(RAW_PAGE),
            winget: None,
        },
    ]
}

/// Rows for the tray `Components` engine group: WebView2 Runtime, LibreOffice, the ArtCraft CLIs
/// (WordCraft/GridCraft/DeckCraft), ImageMagick, PeaZip, Calibre, f3d, the three Microsoft Office
/// applications (ProgID registry) and the Windows PDF Engine (WinRT class registry).
/// CONTRACT: winget-installable rows OR `installed_by_winget` into `available`; rows with
/// `link: None` (WebView2, Office apps, PDF engine) cannot be picked while missing.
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
        // f3d caches its installation probes in `INSTALLATIONS` and is the only engine cache
        // `refresh` clears (`src/formats/f3d_render.rs::refresh`), so a winget install is picked up
        // by the next menu/hover without restart.
        Row {
            name: "f3d",
            available: crate::formats::f3d_render::available() || installed_by_winget(F3D_WINGET),
            link: Some(F3D_PAGE),
            winget: Some(F3D_WINGET),
        },
        // Office apps: no page (not free downloads) and no winget id; a missing row is greyed and
        // unpickable, like WebView2 Runtime and Windows PDF Engine.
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

/// Clear the between-hover player caches, then f3d's installation cache.
/// Clears: `FFPLAY`, `FFPROBE`, `MPV`, `NORMALIZE` and `src/formats/f3d_render.rs::refresh`.
/// WHY: those probes scan app folder, `PATH` and install dirs on every ask, so answers are cached
/// to keep hovers off `PATH`; clearing at tray menu build
/// (`src/shell/tray/menus.rs::populate_context_menu`), winget completion
/// (`src/app/winget.rs::started`) and config load/reload
/// (`src/config/config/settings_io.rs::reset_engine_choices`) lets a newly installed player work
/// without a restart.
/// CONTRACT: does NOT clear `PROBED_CODECS`, `MEDIA_FOUNDATION` or `INSTALLED`; codec/driver
/// changes apply at next process start.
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

/// Whether FFmpeg is disabled through `RHP_DISABLE_FFMPEG` or `DISABLE_FFMPEG`.
/// UNIT: value is trimmed and ASCII-lowercased; truthy = `1`, `true`, `yes`, `on`.
/// CONTRACT: checked before each cache in `ffplay_available_for`, `ffprobe_available_for` and
/// `normalize_available_for`, and at entry of `ffmpeg_named_program`/`find_program` (FFmpeg's
/// three names) and `src/ui/preview_window/subtitle_files.rs::copy_out`; env changes apply
/// without [`refresh`]. mpv is unaffected.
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

/// Path from a `*_path` config value, trimmed; `None` when empty after trim.
/// UNIT: trim mirrors `src/config/config/defaults.rs::sanitize_program_path`.
fn chosen_path(text: &str) -> Option<&Path> {
    let text = text.trim();
    (!text.is_empty()).then(|| Path::new(text))
}

/// Current `ffmpeg_path` from `crate::CONFIG` (empty string on poisoned lock).
/// ORDER: lock released when this returns; probes given the clone never lock `CONFIG`.
fn ffmpeg_path_now() -> String {
    crate::CONFIG
        .lock()
        .map(|config| config.ffmpeg_path.clone())
        .unwrap_or_default()
}

/// Current `mpv_path` from `crate::CONFIG`, same lock/release contract as [`ffmpeg_path_now`].
fn mpv_path_now() -> String {
    crate::CONFIG
        .lock()
        .map(|config| config.mpv_path.clone())
        .unwrap_or_default()
}

/// Cached `(asked_key, answer)` from `slot` only when `asked_key == key`.
/// WHY keyed: a picked path is a different question from the default it replaced, so a config
/// change re-probes instead of reusing the previous answer.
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

/// Store `answer` under `key` in `slot`; ignored on poisoned lock.
fn remember_answer(slot: &Mutex<Option<(String, bool)>>, key: &str, answer: bool) {
    if let Ok(mut cached) = slot.lock() {
        *cached = Some((key.to_string(), answer));
    }
}

/// Whether `ffplay.exe` resolves from the live `ffmpeg_path` (picked folder or detected folders),
/// so FFmpeg can play videos; false when `ffmpeg_disabled()`.
/// CONTRACT: cached in `FFPLAY` under the configured path; cleared only by [`refresh`].
/// XREF: routing via [`ffplay_available_in`] (`src/formats/routing/readers.rs::readers_for`),
/// player check `src/ui/preview_window/pin_install.rs::ffplay_is_here`.
pub fn ffplay_available() -> bool {
    ffplay_available_for(&ffmpeg_path_now())
}

/// Whether `ffplay.exe` resolves under `config`; reads `config.ffmpeg_path` without locking
/// `crate::CONFIG`.
/// WHY: callers already hold the config lock (`src/formats/routing/readers.rs::readers_for`,
/// `src/config/config/settings_io.rs::reset_engine_choices` via
/// `VideoEngine::installed_in`); calling [`ffplay_available`] there would re-lock `CONFIG` on the
/// same thread (see `src/config/config/setting_types.rs::VideoEngine::installed_in`).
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

/// Whether `ffprobe.exe` resolves from the live `ffmpeg_path`; false when `ffmpeg_disabled()`.
/// WHY separate from `ffplay_available`: builds can ship `ffprobe.exe` without `ffplay.exe`;
/// gating on the player once dropped FLAC card facts and previews on such machines.
/// CONTRACT: cached in `FFPROBE` under the configured path; cleared only by [`refresh`].
/// XREF: `src/ui/preview_window/audio_engine.rs::ffprobe_audio_track`,
/// `src/ui/preview_window/video_probe.rs::probe_video_header`.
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

/// Whether `mpv.exe` resolves from the live `mpv_path` (picked file or detected installs).
/// CONTRACT: cached in `MPV` under the configured path; cleared only by [`refresh`]; unaffected by
/// `ffmpeg_disabled()`.
/// XREF: routing `src/ui/preview_window/pin_install.rs::mpv_is_here`, `VideoEngine::installed`,
/// tray `src/shell/tray/menus.rs::populate_context_menu`.
pub fn mpv_available() -> bool {
    mpv_available_for(&mpv_path_now())
}

/// Whether mpv resolves under `config`: picked `mpv_path` while it is still a file, else detected
/// installs (`resolve_mpv`); never locks `crate::CONFIG` (same reason as [`ffplay_available_in`]).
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

/// Whether loudness normalization can run: both `ffmpeg.exe` (the `ebur128` meter) and
/// `ffplay.exe` (applies the measured gain as an `-af volume=` filter) must resolve; false when
/// `ffmpeg_disabled()`.
/// CONTRACT: cached in `NORMALIZE` under the configured `ffmpeg_path`; cleared only by [`refresh`];
/// gates both tray `Normalize` rows (`src/shell/tray/menus.rs::populate_context_menu`) and
/// `src/ui/preview_window/audio_engine.rs::{normalizing_audio, normalizing_video,
/// normalize_available_for, measure_audio_loudness}`.
/// WHY FFmpeg with every video engine: loudness is measured by `ffmpeg`'s `ebur128` pass
/// (`audio_engine.rs::measure_audio_loudness`) and the gain is applied as a filter — ffplay
/// `-af volume=` for sounds/ffplay films, mpv `--af=lavfi=[volume=...]`
/// (`src/ui/preview_window/video_launch.rs::mpv_args`). Sounds with a measured gain always play
/// through ffplay (`audio_engine.rs::player_for_gain`).
/// With mpv playing a film, shape comes from the media-stack header first and `ffprobe` only for
/// containers the stack cannot open (`src/ui/preview_window/video_probe.rs::probe_the_geometry`);
/// seek, hold and subtitles are mpv's own.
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

/// Whether Media Foundation is the only video player here (`!ffplay_available()`).
/// GOTCHA: name reads backwards for routing — `true` means FFmpeg is absent, not that Native is
/// preferred. With FFmpeg installed, videos route to mpv (if present) or FFmpeg before Native
/// (`src/ui/preview_window/video_hw.rs::resolve_video_engine`).
/// CONTRACT: `#[allow(dead_code)]`; no production caller. Only
/// `src/ui/preview_window/tests/video_engine.rs::video_engine_probe` calls it and
/// `src/readers/video_player/playback.rs` links it in docs; routing asks `ffplay_is_here` /
/// `VideoEngine::installed` per engine instead.
#[allow(dead_code)]
pub fn plays_video_natively() -> bool {
    !ffplay_available()
}

/// Whether Media Foundation is started; calls `initialize_apartment()` first.
/// CONTRACT: `MFStartup(MF_VERSION, MFSTARTUP_FULL)` runs once per process via `MEDIA_FOUNDATION`;
/// success latched true, failure latched false (never retried); `MFShutdown` is never called.
/// Decoder enumerations and media reads depend on this returning true.
pub fn mf_started() -> bool {
    initialize_apartment();

    *MEDIA_FOUNDATION.get_or_init(|| unsafe { MFStartup(MF_VERSION, MFSTARTUP_FULL).is_ok() })
}

/// Join the calling thread to a COM apartment (MTA) once per thread, before any WIC/MF object.
/// INVARIANT: sticky per thread (`DONE` set before the call); the `CoInitializeEx` result is
/// discarded on purpose. A thread already in an STA — the tray main thread, initialized
/// `COINIT_APARTMENTTHREADED` in `src/main.rs` — gets `RPC_E_CHANGED_MODE`; objects are still
/// created in its STA. Treating that refusal as failure would empty the tray `Components` decoder
/// rows on every machine.
/// XREF: `src/readers/wic_image.rs::initialize_apartment` is a second, unguarded copy called by
/// `wic_image::factory`.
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

/// Folder to look for FFmpeg programs in from a picked `chosen` path: `chosen` itself when it is
/// a directory, else its parent (hand-edited `config.ini` may hold a folder or an exe path).
fn ffmpeg_folder_of(chosen: &Path) -> Option<PathBuf> {
    if chosen.is_dir() {
        return Some(chosen.to_path_buf());
    }

    chosen.parent().map(Path::to_path_buf)
}

/// Resolve one of FFmpeg's three programs by `name`: `None` when `ffmpeg_disabled()` for those
/// names, else the file in the picked folder (`chosen` dir or parent) if present, else the first
/// `ffmpeg_folders` entry holding it.
/// CONTRACT: per-program fallback, not per-install: a picked folder with `ffprobe.exe` but no
/// `ffplay.exe` still supplies ffprobe while ffplay comes from detection; a folder that lost a
/// program degrades this way instead of rejecting the choice. The tray picker is stricter and
/// requires all three (`src/shell/tray/commands/setters.rs::browse_ffmpeg_path`,
/// `ffmpeg_installation_of`).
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

/// `ffplay.exe` resolved now from live `ffmpeg_path` (see [`ffmpeg_named_program`]); `None` when
/// disabled or absent.
pub fn ffplay_program() -> Option<PathBuf> {
    ffmpeg_named_program(chosen_path(&ffmpeg_path_now()), FFPLAY_NAME)
}

/// `ffprobe.exe` resolved now from live `ffmpeg_path`; same contract as [`ffplay_program`].
pub fn ffprobe_program() -> Option<PathBuf> {
    ffmpeg_named_program(chosen_path(&ffmpeg_path_now()), FFPROBE_NAME)
}

/// `ffmpeg.exe` resolved now from live `ffmpeg_path`; same contract as [`ffplay_program`].
pub fn ffmpeg_program() -> Option<PathBuf> {
    ffmpeg_named_program(chosen_path(&ffmpeg_path_now()), FFMPEG_NAME)
}

/// Detected FFmpeg installations as `ffplay.exe` paths, in `ffmpeg_folders` order, deduplicated.
/// CONTRACT: ignores configured `ffmpeg_path` (callers pair with `resolve_ffmpeg(chosen,
/// installs)`); only folders holding `ffplay.exe` count here — a folder with just
/// `ffprobe.exe`/`ffmpeg.exe` is skipped but still answers `ffmpeg_named_program`.
/// XREF: engine presence is `ffplay_available` / `VideoEngine::installed`; tray path menu
/// `src/shell/tray/submenus.rs::append_video_path_menu`, picker `browse_ffmpeg_path`.
pub fn ffmpeg_installs() -> Vec<PathBuf> {
    let mut seen: HashSet<String> = HashSet::new();
    let mut installs = Vec::new();

    for folder in ffmpeg_folders() {
        let program = folder.join(FFPLAY_NAME);
        if !program.is_file() {
            continue;
        }
        // Dedup key: canonicalized path lowercased, or the raw path lowercased when `canonicalize`
        // fails; the same folder reached via app dir, PATH and winget counts once.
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

/// Candidate folders for FFmpeg programs, in search order: app exe folder, each `PATH` entry,
/// then `winget_ffmpeg_bins(%LOCALAPPDATA%\Microsoft\WinGet\Packages)`.
/// WHY order: first two keep the historical `find_program` order so existing installs resolve
/// unchanged; winget candidates last (mirrors `mpv_folders`).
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

/// Candidate `bin` folders under `%LOCALAPPDATA%\Microsoft\WinGet\Packages` for package dirs
/// whose lowercased name starts with `gyan.ffmpeg`: package root `bin` plus each child
/// directory's `bin` (version-named layout). Paths are not existence-checked here; callers filter
/// with `is_file`. Reads the packages dir and each package dir once; missing dir -> empty vec.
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

/// Detected `mpv.exe` paths in `mpv_folders` order; no deduplication (a path may repeat when the
/// app folder is also on `PATH`).
/// Checks only the app exe dir, `PATH`, `%ProgramFiles%\MPV Player` (winget) and
/// `%ProgramFiles(x86)%\SVP 4\mpv64`; roots come from env vars; nothing walked, registry-read or
/// spawned (see `find_program`).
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

/// Candidate folders for mpv, in order: `own_folder`, each `PATH` entry,
/// `%ProgramFiles%\MPV Player`, `%ProgramFiles(x86)%\SVP 4\mpv64`.
/// WHY: app dir + PATH keep `find_program` order for existing installs; installer folders are
/// appended (mirrors `ffmpeg_folders`). Pure over injected env values for tests.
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

/// Join `MPV_NAME` onto each folder and keep only paths where `exists` returns true (production
/// passes `Path::is_file`; tests inject).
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

/// `chosen` while it is still a file, else `installs.first()`.
/// WHY file-only check: the choice is a user-set path and installs are only detection defaults; a
/// portable/self-built mpv outside `mpv_installs` must still win (requiring membership would
/// silently drop the pick). Tray path menu marks this result
/// (`src/shell/tray/submenus.rs::append_video_path_menu`); launches resolve through
/// `src/ui/preview_window/video_hw.rs::mpv_program`.
pub fn resolve_mpv(chosen: Option<&Path>, installs: &[PathBuf]) -> Option<PathBuf> {
    match chosen {
        Some(chosen) if chosen.is_file() => Some(chosen.to_path_buf()),
        _ => installs.first().cloned(),
    }
}

/// FFmpeg install marked in use by the tray path menu: `chosen` while it is a file, else the
/// chosen folder's `ffplay.exe` when `chosen` is a folder/its parent holds one, else
/// `installs.first()`.
/// CONTRACT: a picked file is returned verbatim even when it names `ffmpeg.exe`/`ffprobe.exe`;
/// launches resolve the player by name via `ffplay_program` / `ffmpeg_named_program`, not this.
/// XREF: only caller `src/shell/tray/submenus.rs::append_video_path_menu`.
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

/// Installation represented by a picked program: `Some(folder/ffplay.exe)` when `picked`'s file
/// name is one of `FFMPEG_NAME`/`FFPLAY_NAME`/`FFPROBE_NAME` (ASCII case-insensitive) and
/// `picked`'s parent folder holds all three as files; `None` otherwise.
/// CONTRACT: picked file itself need not exist; only its name and the parent's contents count.
/// Picker stores this result (`src/shell/tray/commands/setters.rs::browse_ffmpeg_path`), so any of
/// the three picks the same install and partial folders are rejected with a dialog.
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

/// Find `name` in the app exe folder, then each `PATH` entry (first `is_file` hit); generic
/// counterpart of `mpv_folders`/`ffmpeg_folders` for f3d (`src/formats/f3d_render.rs`) and
/// `winget.exe`.
/// CONTRACT: `None` for FFmpeg's three names when `ffmpeg_disabled()`; nothing spawned (the PATH
/// holds the answer; spawning to test existence is rejected).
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

/// Locate `winget.exe`: `%LOCALAPPDATA%\Microsoft\WindowsApps\winget.exe` if a file, else
/// `find_program("winget.exe")` (`PATH`); `None` if absent.
/// CONTRACT: gates `Components -> Install` (`src/shell/tray/submenus.rs::append_codecs_menu`) and
/// `src/app/winget.rs::install`; without it, `Components` rows stay link-only.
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

/// Engines installable with `winget`: `video()` rows with `winget` set (MPV, FFmpeg (ffplay)),
/// then `engines()` rows with `winget` set (LibreOffice, WordCraft, GridCraft, DeckCraft,
/// ImageMagick, PeaZip, Calibre, f3d), in that order.
/// INVARIANT: fixed table independent of availability; `Components -> Install` ids are
/// `ID_TRAY_INSTALL_BASE + index` into this list, and `src/shell/tray/submenus.rs::install_engine`
/// re-reads the list by index and re-checks `row.available`.
pub fn installable() -> Vec<Row> {
    let mut rows = video();
    rows.extend(engines());
    rows.retain(|row| row.winget.is_some());
    rows
}

/// Winget package ids that completed installation during this run (`note_installed`), ORed into
/// row availability by `installed_by_winget`.
/// WHY: `imagemagick_render::available` (`ENGINE` Lazy), `peazip_render::available` (`BACKENDS`
/// Lazy) and `calibre_render::available` (`converter`'s `FOUND` Lazy) scan once per process, so
/// an engine installed mid-run would read missing until restart. LibreOffice and CLI Office
/// engines re-probe the filesystem per call; f3d's cache is cleared by `refresh`.
/// CONTRACT: never cleared (valid for the rest of the run).
static INSTALLED: Lazy<Mutex<HashSet<&'static str>>> = Lazy::new(|| Mutex::new(HashSet::new()));

/// Record `id` as installed this run (`src/app/winget.rs::started`, exit code 0 only).
pub fn note_installed(id: &'static str) {
    if let Ok(mut installed) = INSTALLED.lock() {
        installed.insert(id);
    }
}

/// Whether `id` is in `INSTALLED`; false on poisoned lock.
fn installed_by_winget(id: &str) -> bool {
    INSTALLED
        .lock()
        .map(|installed| installed.contains(id))
        .unwrap_or(false)
}

/// Whether a video decoder MFT is registered for `subtype`, cached per full GUID in
/// `PROBED_CODECS` (never cleared by [`refresh`]).
/// CONTRACT: `MFTEnumEx` filters on input type (`MFMediaType_Video`, `subtype`), output any; key =
/// `(subtype.data1, data2, data3, data4)`; `enumerate_video_decoder` returns false when
/// `mf_started()` is false.
fn video_decoder(subtype: &GUID) -> bool {
    let key = ProbedCodec::Video(subtype.data1, subtype.data2, subtype.data3, subtype.data4);
    if let Some(answer) = probed_codec(&key) {
        return answer;
    }

    let answer = enumerate_video_decoder(subtype);
    remember_probed_codec(key, answer);
    answer
}

/// Uncached video decoder probe: `MFTEnumEx(MFT_CATEGORY_VIDEO_DECODER, DECODER_ENUM_FLAGS,
/// Some(input), None)`; suitable iff the call succeeds and `count > 0`.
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

    // SAFETY: on success `MFTEnumEx` returns a CoTaskMemAlloc'd array of `count` owned
    // `Option<IMFActivate>`; release each entry, then free the array with `CoTaskMemFree`.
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

/// Whether an audio decoder MFT is registered for `subtype`, cached per full GUID in
/// `PROBED_CODECS` (never cleared by [`refresh`]).
/// CONTRACT: same probe shape as `video_decoder` with `MFMediaType_Audio` /
/// `MFT_CATEGORY_AUDIO_DECODER`. Hover playback does not trust it — a registered decoder is not
/// proof a file plays; MF `audio_probe` / ffprobe decide (`src/readers/video_player.rs::audio_probe`,
/// `src/ui/preview_window/audio_engine.rs::ffprobe_audio_track`).
fn audio_decoder(subtype: &GUID) -> bool {
    let key = ProbedCodec::Audio(subtype.data1, subtype.data2, subtype.data3, subtype.data4);
    if let Some(answer) = probed_codec(&key) {
        return answer;
    }

    let answer = enumerate_audio_decoder(subtype);
    remember_probed_codec(key, answer);
    answer
}

/// Uncached audio decoder probe: `MFTEnumEx(MFT_CATEGORY_AUDIO_DECODER, DECODER_ENUM_FLAGS,
/// Some(input), None)`; suitable iff the call succeeds and `count > 0`.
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

/// Whether any WIC imaging component reports one of `mime_types` via `GetMimeTypes`, cached in
/// `PROBED_CODECS` under `ProbedCodec::Image(first_mime)` (never cleared by [`refresh`]).
/// CONTRACT: enumerates `WICDecoder` components (`any_image_component`); nothing decoded, no file
/// read. GOTCHA: key uses only `mime_types[0]`.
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

/// Whether any WIC imaging component claims one of `extensions` via `GetFileExtensions`, cached
/// in `PROBED_CODECS` under `ProbedCodec::ImageExtensions(first_extension)`.
/// WHY separate from `image_codec`: the Raw Image Extension does not name every raw by MIME type;
/// it reports the file extensions it decodes (one decoder for every camera container).
/// GOTCHA: key uses only `extensions[0]`.
fn image_codec_extension(extensions: &'static [&'static str]) -> bool {
    let key = ProbedCodec::ImageExtensions(extensions.first().copied().unwrap_or(""));
    if let Some(answer) = probed_codec(&key) {
        return answer;
    }

    let answer = any_image_component(|info| component_claims_any(info, extensions));
    remember_probed_codec(key, answer);
    answer
}

/// Walk imaging-factory decoder components (`IWICBitmapCodecInfo`) until `claims` returns true.
/// CONTRACT: `WICDecoder` enumerator, batches of 8; `S_FALSE` marks the last batch; enumerator
/// error or empty batch -> false; entries not casting to `IWICBitmapCodecInfo` are skipped.
fn any_image_component(claims: impl Fn(&IWICBitmapCodecInfo) -> bool) -> bool {
    // COM apartment required before WIC (`wic_image::factory` also calls its own
    // `initialize_apartment`); idempotent per thread.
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

        // `S_FALSE` (success, fewer items) means this was the last batch; entries above were real.
        if result == windows::Win32::Foundation::S_FALSE {
            return false;
        }
    }
}

/// Whether component `info`'s `GetMimeTypes` list contains `mime` (ASCII case-insensitive, whole
/// entry). UNIT: fixed UTF-16 buffer; a `GetMimeTypes` error (e.g. oversized list) -> false.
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

/// Whether component `info`'s `GetFileExtensions` list contains any of `extensions`: each entry
/// has leading `.` trimmed, ASCII case-insensitive, whole-entry match.
/// WHY read once per component: `reported_list` is split once regardless of candidate count.
/// UNIT: fixed UTF-16 buffer; a `GetFileExtensions` error -> false.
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

/// Split a component's reported UTF-16 buffer into trimmed comma-separated entries.
/// UNIT: end = first NUL in `buffer`, capped by `written` (UTF-16 units); lossy UTF-16 decode;
/// entries trimmed, empty entries kept; no case folding (callers use `eq_ignore_ascii_case`).
/// GOTCHA: WIC reports one comma-separated list (e.g. HEIF `image/heic,image/heif,...`, JPEG XL
/// `image/JXL`); match whole entries, never substrings.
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

/// Whether a COM ProgID is registered (`CLSIDFromProgID` succeeds); registry lookup only, no
/// engine started.
/// XREF: tray `Components` Office rows (`engines()`); per-hover page-source decision
/// `src/formats/office_formats.rs::{app_installed, any_app_installed}`, reached through
/// `src/formats/routing/readers.rs::readers_for` (`Reader::Office`).
pub(crate) fn prog_id_installed(prog_id: &str) -> bool {
    let wide: Vec<u16> = prog_id.encode_utf16().chain(std::iter::once(0)).collect();

    unsafe { CLSIDFromProgID(windows::core::PCWSTR(wide.as_ptr())).is_ok() }
}

/// Whether `class` (full HKLM-relative key path) exists under `HKEY_LOCAL_MACHINE`: opens with
/// `KEY_READ`, closes; no value read and no activation.
/// Caller: `engines()` PDF engine row with `PDF_ENGINE_CLASS`.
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

/// `MFStartup` success latched once per process; never cleared by `refresh` (see `mf_started`).
static MEDIA_FOUNDATION: OnceLock<bool> = OnceLock::new();

/// Cached `(asked ffmpeg_path, ffplay answer)`; cleared by [`refresh`].
/// WHY keyed: a newly picked folder re-probes instead of inheriting the previous path's answer.
static FFPLAY: Lazy<Mutex<Option<(String, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Cached `(asked ffmpeg_path, ffprobe answer)`; cleared by [`refresh`] (see [`ffprobe_available`]).
static FFPROBE: Lazy<Mutex<Option<(String, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Cached `(asked mpv_path, mpv answer)`; cleared by [`refresh`] (see [`mpv_available`]).
static MPV: Lazy<Mutex<Option<(String, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Cached `(asked ffmpeg_path, normalize answer)`: both `ffmpeg.exe` (meter) and `ffplay.exe`
/// (gain filter) must resolve; cleared by [`refresh`] (see [`normalize_available`]).
static NORMALIZE: Lazy<Mutex<Option<(String, bool)>>> = Lazy::new(|| Mutex::new(None));

/// Cache key for one media-stack answer: decoder GUID or picture-codec probe identity.
/// INVARIANT: `Image`/`ImageExtensions` key on the first entry of their probe list only, so all
/// sets passed to `image_codec`/`image_codec_extension` must have distinct first entries.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum ProbedCodec {
    /// Video decoder MFT probe for one format GUID, stored as `(data1, data2, data3, data4)`.
    Video(u32, u16, u16, [u8; 8]),
    /// Audio decoder MFT probe for one format GUID, same layout as `Video`.
    Audio(u32, u16, u16, [u8; 8]),
    /// WIC MIME-claim probe keyed by the first MIME type of the set (`image_codec`).
    Image(&'static str),
    /// WIC file-extension-claim probe keyed by the first extension of the set
    /// (`image_codec_extension`); distinct from `Image` because it asks a different WIC field.
    ImageExtensions(&'static str),
}

/// Process-lifetime cache of media-stack answers (`ProbedCodec` -> bool), for WIC/MFT
/// enumerations that are expensive and repeated on every menu build.
/// CONTRACT: never cleared by [`refresh`] or config reload; codec changes apply at next process
/// start.
static PROBED_CODECS: Lazy<Mutex<HashMap<ProbedCodec, bool>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// Cached answer for `key`; `None` when absent or the lock is poisoned.
fn probed_codec(key: &ProbedCodec) -> Option<bool> {
    PROBED_CODECS
        .lock()
        .ok()
        .and_then(|probes| probes.get(key).copied())
}

/// Insert `answer` for `key`; ignored on poisoned lock.
fn remember_probed_codec(key: ProbedCodec, answer: bool) {
    if let Ok(mut probes) = PROBED_CODECS.lock() {
        probes.insert(key, answer);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// `installable()` = winget-installable engine rows only, in tray order: MPV, FFmpeg (ffplay),
    /// LibreOffice, WordCraft, GridCraft, DeckCraft, ImageMagick, PeaZip, Calibre, f3d.
    /// Asserts: every row has `winget` and `link`, ids unique, and `video()` keeps a Store-page
    /// row (`link` contains `apps.microsoft.com`) with `winget: None`.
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

        // Store codecs have a page and no winget id: rows this app cannot install.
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

    /// Every `images()` row: `winget: None`; either `available` or a `link`; Camera Raw row links
    /// `RAW_PAGE`; WebP row links `WEBP_PAGE`.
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

    /// Sorted `winget` ids of `installable()` equal the exact ten-id table (3 ArtCraft, PeaZip,
    /// Gyan.FFmpeg, ImageMagick, LibreOffice, calibre, f3d, shinchiro.mpv). Guards against adding a
    /// row without its package id.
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

    /// `mpv_folders` + `mpv_installs_in`: candidates in order app dir, PATH entries, then
    /// `MPV Player`, then `SVP 4\mpv64`, each `mpv.exe`.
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

    /// `mpv_folders(None, None, Some("a-root"), Some("b-root"))` yields only `a-root\MPV Player`
    /// and `b-root\SVP 4\mpv64` joined onto injected roots.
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

    /// `mpv_installs_in` keeps only folders whose injected `exists` accepts `mpv.exe`.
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

    /// `resolve_mpv` returns `chosen` while it is a file, even when not in `installs` (test uses
    /// `current_exe` so the answer is machine-independent).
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

    /// `resolve_mpv` with a nonexistent `chosen` falls back to `installs[0]`.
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

    /// `resolve_mpv`: `None` choice -> first install; empty installs -> `None` for both `None` and
    /// a gone choice.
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

    /// `ffmpeg_installation_of` returns `folder/ffplay.exe` for any of the three program names when
    /// the folder holds all three; `None` for a folder holding only `ffprobe.exe` and for an
    /// unrelated filename. Also asserts `ffmpeg_named_program` takes the picked folder's program per
    /// name and falls back to detection for a name the partial folder lacks.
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

        // Per-program resolution: picked folder's own file when present, detection otherwise —
        // a partial folder's ffprobe still answers while ffplay comes from detected installs.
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

    /// `winget_ffmpeg_bins` yields the FFmpeg package's version `bin` dir, never candidates from
    /// another package, and empty for a missing packages folder.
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

    /// `resolve_ffmpeg`: a `chosen` file wins even when not an ffplay (test uses `current_exe`);
    /// `None` -> first install; gone choice with empty installs -> `None`.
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
