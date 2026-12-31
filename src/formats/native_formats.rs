//! Per-kind/per-file native job table: which of this app's own readers draws a file.
//!
//! `src/formats/routing.rs::{kind_of, resolve}` decide what a file is; `job_for` narrows a settled kind to the
//! native reader or browser handoff that does the work. `PreviewType::Images` is the multi-reader
//! case: `NativeJob::Picture` (`image` crate), `NativeJob::PictureCodec`
//! (`src/ui/preview_window/load.rs::load_static_image`: `developed_preview` for linear-RGB scanner
//! raws first, then WIC codec, then `src/readers/dds_image.rs`/`src/readers/webp_image.rs` via
//! `picture_from_codec`; the camera embedded preview `raw_preview::preview` is the last fallback
//! after ImageMagick in `src/ui/preview_window/load_dispatch.rs::load_media_of_kind` ->
//! `src/ui/preview_window/load.rs::load_raw_preview`),
//! and the `Animated*` jobs chosen from the file head.
//!
//! Crates/readers behind jobs (a job names the work, not a crate):
//! - `image` crate: `Picture`, comic plate/project picture decode, APNG frames;
//! - WIC + in-app decoders: `PictureCodec`; `gif` crate: `AnimatedGif`; libwebp: `AnimatedWebp`;
//! - Windows Media Foundation: `AnimatedHeif`, `VideoMediaFoundation`; audio playback picks
//!   Media Foundation or `ffplay` through `src/ui/preview_window/audio_engine.rs::playing_player`;
//! - `jxl-oxide`: `AnimatedJxl`; `zip`: `ArchiveZip`, zip comic plates, `Project` members;
//! - `unrar`: `ArchiveRar`, rar comic plates; `sevenz_rust2`/`tar`: 7z/tar listings.
//!
//! ORDER: bytes beat name where bytes settle it (`src/readers/archive_listing.rs::kind_of` magic
//! probe first, `picture_job` head first). A job never decides whether a file is previewed and
//! never asks a gate; the kind claim/gate ran earlier (`src/formats/routing.rs::kind_of`, `::resolve`).
//!
//! Engine kinds (`Peazip`, `Calibre`, `Document`, `Libre`, `Models`, `Magick`) return `None`;
//! their reader is named by `src/formats/routing.rs::chain`, not this table.

use crate::config::config::{AppConfig, PreviewType};
use crate::readers::{archive_listing, metafile_image, psd_image, wic_image};
use std::path::Path;

/// Which native reader/handoff draws a file; a job names the work, not a crate.
///
/// `SvgDocument` and `FontSpecimen` are two-step handoffs (measure/probe here, render in
/// WebView2); `tone_map` is a pixel transform rather than a job and is not listed here.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum NativeJob {
    /// `image` crate decoders for formats it carries, bounded by `image_decode_limits()`.
    Picture,
    /// Codec-path names (`src/readers/wic_image.rs::CODEC_EXTENSIONS`): `load_static_image` tries
    /// embedded raw preview first (`src/readers/raw_preview.rs::developed_preview`), then
    /// `src/ui/preview_window/load.rs::picture_from_codec` (WIC codec, then
    /// `src/readers/dds_image.rs`, then `src/readers/webp_image.rs`); covers camera raw,
    /// AVIF/HEIC/JXL/WebP/DDS/ICO/CUR and other codec-path names, while `image` crate formats go
    /// to `Picture`.
    PictureCodec,
    /// Animated GIF: streamed frame by frame through the shared animation queue; a one-frame
    /// file falls back to the still `Picture` path.
    AnimatedGif,
    /// Animated PNG (APNG, `acTL` chunk): same streaming path; frames decoded by `image`'s PNG
    /// decoder.
    AnimatedApng,
    /// Animated WebP: decoded by libwebp (`webp_animation`), not the WIC codec.
    AnimatedWebp,
    /// AVIF/HEIF sequence (ISO-BMFF `avis`/`msf1` brands): Windows Media Foundation source reader
    /// decodes frames; AV1/HEVC decoder packages may be missing, `None` falls back to still WIC
    /// path (`src/readers/heif_sequence.rs`).
    AnimatedHeif,
    /// Animated JPEG XL: decoded by `jxl-oxide` (`src/readers/jxl_image.rs`); no Windows codec
    /// involved.
    AnimatedJxl,
    /// Photoshop document (`.psd`/`.psb`): decoded for its merged composite past layers
    /// (`src/readers/psd_image.rs`).
    Psd,
    /// Design container (Krita/OpenRaster/Procreate/other zip design formats): reads embedded
    /// merged image/thumbnail; loader (`src/ui/preview_window/load.rs::load_design_preview`) falls
    /// back to `src/readers/eps_image.rs` for `.ai`/PostScript drawings (`src/readers/project_image.rs`).
    Project,
    /// Encapsulated PostScript (Vector EPS spellings; direct-kind test also passes `.ai`): reads
    /// embedded metafile/TIFF preview without interpreting PostScript; `None` if none
    /// (`src/readers/eps_image.rs`). `.ai` normally routes as Design and reaches `eps_image`
    /// through `load_design_preview` fallback.
    Eps,
    /// Windows metafile (`.wmf`/`.emf`): replayed by the system drawing layer at target box
    /// (`src/readers/metafile_image.rs`).
    Metafile,
    /// PDF: page rendered by the Windows PDF engine (`src/readers/pdf_preview.rs`).
    Pdf,
    /// Comic: first plate read out of `.cbz`/`.cbr`/`.cbc` container (`src/readers/comic_preview.rs`).
    Comic,
    /// Zip listing only (container, not preview) via `zip` (`src/readers/archive_listing.rs::read_zip`).
    ArchiveZip,
    /// 7z listing via `sevenz_rust2` (`src/readers/archive_listing.rs::read_sevenz`).
    ArchiveSevenZ,
    /// RAR listing via `unrar` (`src/readers/archive_listing.rs::read_rar`).
    ArchiveRar,
    /// tar listing via `tar` (`src/readers/archive_listing.rs::read_tar`).
    ArchiveTar,
    /// gzip-compressed tar listing (`tgz` or `.tar.gz`), inflated bounded by `MAX_INFLATED_BYTES`
    /// (`src/readers/archive_listing.rs::read_targz`).
    ArchiveTarGz,
    /// Text page: decoded, styled on demand, painted with configured theme and Markdown mode
    /// (`src/ui/preview_window/load.rs::load_text_preview`).
    Text,
    /// SVG document: measured here, drawn by WebView2 (two steps, one job;
    /// `src/readers/svg_preview.rs`, `src/engines/webview_preview.rs`).
    SvgDocument,
    /// Font specimen: two font tables parsed here (`cmap`, `name`), glyphs drawn by WebView2
    /// (`src/readers/font_preview.rs`).
    FontSpecimen,
    /// Video played by Windows Media Foundation in this app's own window.
    VideoMediaFoundation,
    /// Sound: painted as the audio card (`src/ui/preview_window/audio_engine.rs::load_audio_card`);
    /// actual player (Media Foundation vs `ffplay`) is `playing_player` over
    /// `src/readers/audio_track.rs::Track::player` (normalize+gain forces `ffplay`). Own job
    /// because the loader waits for a frame/shape for video but not for sound.
    AudioMediaFoundation,
}

/// Native job that reads `path` as `kind`, or `None` when no native reader handles `kind`.
///
/// CONTRACT: `kind` is already settled by `src/formats/routing.rs::kind_of`/`resolve`; this only
/// selects the native reader or browser handoff. No kind gate or preview yes/no decision here.
///
/// ORDER: bytes beat name where they settle a result: `archive_job` uses
/// `src/readers/archive_listing.rs::kind_of` (magic then extension), `picture_job` uses the file
/// head, `page_job` delegates to `src/formats/routing.rs::page_of` (PDF page spelling or `.ai`
/// header on disk), `drawing_job` to `src/formats/routing.rs::drawing_of` (name only);
/// `design_job` uses `src/readers/psd_image.rs::is_psd_file`.
///
/// INVARIANT: never locks `CONFIG`: callers pass an `AppConfig` snapshot (e.g.
/// `src/ui/preview_window/hover_facts.rs::HoverFacts::read` clones `CONFIG` under one short lock
/// and drops the guard before calling); pass `config` into callees.
///
/// `facts` is the hover's already-read directory entry (`src/formats/head.rs::Facts`): only
/// `page_job` -> `src/formats/routing.rs::page_of` consumes it (`needs_download` for a cloud
/// `.ai`); `None` is valid. GOTCHA: job selection can still open the file (archive probe,
/// picture head, `.ai` offset).
pub fn job_for(
    path: &Path,
    kind: PreviewType,
    config: &AppConfig,
    facts: Option<&crate::formats::head::Facts>,
) -> Option<NativeJob> {
    match kind {
        PreviewType::Images => Some(picture_job(path)),
        PreviewType::Design => Some(design_job(path)),
        PreviewType::Vector => Some(drawing_job(path)),
        PreviewType::Ebook => Some(page_job(path, config, facts)),
        PreviewType::Archives => archive_job(path),
        PreviewType::Text => Some(NativeJob::Text),
        PreviewType::Fonts => Some(NativeJob::FontSpecimen),
        PreviewType::Videos => Some(NativeJob::VideoMediaFoundation),
        // Sound: job names the native path; actual player is `playing_player` over
        // `src/readers/audio_track.rs::Track::player`; card painted by
        // `src/ui/preview_window/audio_engine.rs::load_audio_card`.
        PreviewType::Audio => Some(NativeJob::AudioMediaFoundation),

        // Engine-drawn kinds have no native job; reader comes from `src/formats/routing.rs::chain`. `Magick`
        // output is an engine-developed PNG, not read by a native job here.
        PreviewType::Peazip
        | PreviewType::Calibre
        | PreviewType::Document
        | PreviewType::Libre
        | PreviewType::Models
        | PreviewType::Magick => None,
    }
}

/// Picture job: animated reader when the file head says it plays, else `PictureCodec` when
/// `src/readers/wic_image.rs::is_codec_file(path)`, else `Picture`.
///
/// ORDER: `src/formats/head.rs::picture_nature(path)` runs first;
/// `src/formats/head.rs::PictureForm::Plays(family)` maps Gif/Webp/Apng/Heif/Jxl to the matching
/// `Animated*`. `Still`, `Unplayable`, `Paged`, or an unreadable head fall through to the
/// codec-extension check, so one-frame GIF/WebP/APNG, still AVIF/HEIC/JXL, and missing/cloud
/// files take the still path (`PictureCodec` if the name matches codec extensions, else `Picture`).
///
/// Evidence read from headers: GIF frame blocks, PNG `acTL`, WebP `ANIM`, ISO-BMFF
/// `avis`/`msf1` brands, JXL codestream header. No pixels decoded; header walks may seek past
/// the head window (`src/formats/head.rs::facts`).
///
/// Takes no `AppConfig` and locks nothing: which reader draws a picture is not a list's answer.
pub fn picture_job(path: &Path) -> NativeJob {
    use crate::formats::head::{PictureFamily, PictureForm};

    if let Some(nature) = crate::formats::head::picture_nature(path) {
        match nature.form {
            PictureForm::Plays(PictureFamily::Gif) => return NativeJob::AnimatedGif,
            PictureForm::Plays(PictureFamily::Webp) => return NativeJob::AnimatedWebp,
            PictureForm::Plays(PictureFamily::Apng) => return NativeJob::AnimatedApng,
            PictureForm::Plays(PictureFamily::Heif) => return NativeJob::AnimatedHeif,
            PictureForm::Plays(PictureFamily::Jxl) => return NativeJob::AnimatedJxl,
            PictureForm::Still | PictureForm::Unplayable | PictureForm::Paged => {}
        }
    }

    if wic_image::is_codec_file(path) {
        return NativeJob::PictureCodec;
    }

    NativeJob::Picture
}

/// Design job: `.psd`/`.psb` -> `Psd`; every other Design name -> `Project` (name-only check;
/// loader then tries `src/readers/project_image.rs::decode` and falls back to
/// `src/readers/eps_image.rs::decode`).
fn design_job(path: &Path) -> NativeJob {
    if psd_image::is_psd_file(path) {
        return NativeJob::Psd;
    }

    NativeJob::Project
}

/// Vector job from name alone: `src/formats/routing.rs::drawing_of` == `Svg` -> `SvgDocument`;
/// else `src/readers/metafile_image.rs::is_metafile_name` -> `Metafile`; else `Eps` (EPS spellings;
/// the direct-kind test also passes `.ai`, which normally routes as Design).
///
/// WHY router's answer: the image list can still name `.svg`, and
/// `src/formats/routing.rs::claim_images` reaches `Vector` via the same `drawing_of`; a metafile
/// answered as SVG would be handed to the browser engine and never filled.
fn drawing_job(path: &Path) -> NativeJob {
    if crate::formats::routing::drawing_of(path) == crate::formats::routing::Drawing::Svg {
        return NativeJob::SvgDocument;
    }

    if metafile_image::is_metafile_name(path) {
        return NativeJob::Metafile;
    }

    NativeJob::Eps
}

/// Ebook job: delegates to `src/formats/routing.rs::page_of(path, config, facts)` -> `Pdf` or `Comic`.
///
/// WHY: `.cbz` and `book.pdf` share `PreviewType::Ebook`; the router already settled page vs
/// comic to reach the kind, so repeating that read here would open the file twice. `Pdf` iff
/// name is in `[ebook]` with spelling `pdf`/`pdfa`/`epdf`, or `.ai` whose PDF header is present
/// and not cloud-remote (`src/readers/pdf_preview.rs::is_pdf_file_in_of`,
/// `src/formats/ebook_formats.rs::page_spelling`); everything else in the kind is `Comic`.
fn page_job(
    path: &Path,
    config: &AppConfig,
    facts: Option<&crate::formats::head::Facts>,
) -> NativeJob {
    match crate::formats::routing::page_of(path, config, facts) {
        crate::formats::routing::Page::Pdf => NativeJob::Pdf,
        crate::formats::routing::Page::Comic => NativeJob::Comic,
    }
}

/// Archive job: `src/readers/archive_listing.rs::kind_of(path)` (magic probe first, extension/name fallback)
/// mapped to `Archive*`; `None` if no container kind. Listing only, no extraction.
fn archive_job(path: &Path) -> Option<NativeJob> {
    let kind = archive_listing::kind_of(path)?;

    Some(match kind {
        archive_listing::ArchiveKind::Zip => NativeJob::ArchiveZip,
        archive_listing::ArchiveKind::SevenZ => NativeJob::ArchiveSevenZ,
        archive_listing::ArchiveKind::Rar => NativeJob::ArchiveRar,
        archive_listing::ArchiveKind::Tar => NativeJob::ArchiveTar,
        archive_listing::ArchiveKind::TarGz => NativeJob::ArchiveTarGz,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::config::config::AppConfig;
    use crate::formats::routing;
    use std::path::PathBuf;

    fn job_for_name(name: &str, kind: PreviewType) -> Option<NativeJob> {
        job_for(&PathBuf::from(name), kind, &AppConfig::default(), None)
    }

    /// `image` crate names -> `Picture`; `src/readers/wic_image.rs::is_codec_file` names -> `PictureCodec`.
    /// Moving names (gif/png/webp/avif/heic/jxl) are decided by bytes in
    /// `a_picture_job_is_what_the_bytes_say_rather_than_what_the_name_says`; these paths do not
    /// exist so the head returns nothing and the codec extension check decides.
    #[test]
    fn a_picture_is_the_decoder_that_carries_the_format() {
        for (name, job) in [
            ("photo.jpg", NativeJob::Picture),
            ("scan.tif", NativeJob::Picture),
            ("vector.bmp", NativeJob::Picture),
            ("texture.dds", NativeJob::PictureCodec),
            ("shot.heic", NativeJob::PictureCodec),
            ("picture.avif", NativeJob::PictureCodec),
            // Missing file: `picture_nature` returns None, so `page.png` is still `Picture`.
            ("page.png", NativeJob::Picture),
            ("clip.gif", NativeJob::Picture),
        ] {
            assert_eq!(
                job_for_name(name, PreviewType::Images),
                Some(job),
                "`{name}` is read by {job:?}"
            );
        }
    }

    /// Container kind via `src/readers/archive_listing.rs::kind_of`: magic probe first, extension/name fallback
    /// (nonexistent test paths hit the fallback: `xpi` -> Zip, `tgz` and dotted `.tar.gz` ->
    /// TarGz); `notes.txt` -> `None`.
    #[test]
    fn a_container_is_read_by_the_reader_its_own_bytes_name() {
        for (name, job) in [
            ("archive.zip", NativeJob::ArchiveZip),
            ("package.xpi", NativeJob::ArchiveZip),
            ("backup.7z", NativeJob::ArchiveSevenZ),
            ("bundle.rar", NativeJob::ArchiveRar),
            ("sources.tar", NativeJob::ArchiveTar),
            ("sources.tgz", NativeJob::ArchiveTarGz),
            ("sources.tar.gz", NativeJob::ArchiveTarGz),
        ] {
            assert_eq!(
                job_for_name(name, PreviewType::Archives),
                Some(job),
                "`{name}` is listed by {job:?}"
            );
        }

        assert_eq!(
            job_for_name("notes.txt", PreviewType::Archives),
            None,
            "and a name no container reader opens is not a container"
        );
    }

    /// `Ebook` splits into `Pdf` vs `Comic`; `page_job` must equal `src/formats/routing.rs::page_of` for every
    /// name, since a disagreement would render a comic as PDF or vice versa.
    #[test]
    fn a_page_is_the_pdf_reader_or_the_comic_one() {
        let config = AppConfig::default();

        for (name, job) in [
            ("book.pdf", NativeJob::Pdf),
            ("archived.pdfa", NativeJob::Pdf),
            ("chapter.cbz", NativeJob::Comic),
            ("chapter.cbr", NativeJob::Comic),
            ("chapter.cbc", NativeJob::Comic),
        ] {
            let path = PathBuf::from(name);
            let half = routing::page_of(&path, &config, None);

            assert_eq!(
                job_for(&path, PreviewType::Ebook, &config, None),
                Some(job),
                "`{name}` is read by {job:?}"
            );
            assert_eq!(
                half,
                match job {
                    NativeJob::Pdf => routing::Page::Pdf,
                    _ => routing::Page::Comic,
                },
                "and the router's answer to which half of the kind it is is the same one"
            );
        }
    }

    /// Vector names -> `SvgDocument`/`Metafile`/`Eps` via `drawing_job` (test passes `artwork.ai`
    /// through Vector directly); Design names -> `Psd` for `.psd`/`.psb`, else `Project`.
    #[test]
    fn a_drawing_and_a_document_reach_the_reader_that_replays_them() {
        for (name, job) in [
            ("art.svg", NativeJob::SvgDocument),
            ("clipart.emf", NativeJob::Metafile),
            ("sketch.wmf", NativeJob::Metafile),
            ("art.eps", NativeJob::Eps),
            ("artwork.ai", NativeJob::Eps),
        ] {
            assert_eq!(
                job_for_name(name, PreviewType::Vector),
                Some(job),
                "`{name}` is read by {job:?}"
            );
        }

        for (name, job) in [
            ("layered.psd", NativeJob::Psd),
            ("large.psb", NativeJob::Psd),
            ("project.kra", NativeJob::Project),
            ("project.ora", NativeJob::Project),
        ] {
            assert_eq!(
                job_for_name(name, PreviewType::Design),
                Some(job),
                "`{name}` is read by {job:?}"
            );
        }
    }

    /// Engine-drawn kinds (`Peazip`, `Calibre`, `Document`, `Libre`, `Magick`) return `None`;
    /// `Models` does too in `job_for`. Their reader comes from `src/formats/routing.rs::chain`,
    /// keeping an engine from being reached twice.
    #[test]
    fn the_engine_kinds_have_no_native_job() {
        for kind in [
            PreviewType::Peazip,
            PreviewType::Calibre,
            PreviewType::Document,
            PreviewType::Libre,
            PreviewType::Magick,
        ] {
            assert_eq!(
                job_for_name("anything.any", kind),
                None,
                "{kind:?} is drawn by an engine, which this table does not name"
            );
        }
    }

    /// Seam test: `src/formats/routing.rs::kind_of` -> `job_for` returns `Some` for one name per
    /// native kind. Bare relative test names rely on absent files, so `kind_of` uses name/content
    /// fallbacks and `job_for` must still select a job (`sources.tar.gz` -> TarGz by dotted name,
    /// missing `clip.gif` -> Picture, `chapter.cbz`/`book.pdf` -> Comic/Pdf via router).
    #[test]
    fn every_name_that_reaches_a_native_kind_reaches_a_job() {
        let config = AppConfig::default();

        for name in [
            "photo.jpg",
            "texture.dds",
            "clip.gif",
            "notes.txt",
            "sources.tar.gz",
            "chapter.cbz",
            "book.pdf",
            "art.svg",
            "layered.psd",
            "specimen.woff2",
            "film.mp4",
        ] {
            let path = PathBuf::from(name);
            let kind = routing::kind_of(&path, &config)
                .unwrap_or_else(|| panic!("`{name}` reaches a kind"));

            assert!(
                job_for(&path, kind, &config, None).is_some(),
                "`{name}` reaches {kind:?}, which has a reader of this app's own"
            );
        }
    }

    /// Bytes beat name in `picture_job`: one-frame GIF -> `Picture` (animated reader never
    /// asked); moving GIF bytes under `.docx` -> `AnimatedGif` (no gate here); APNG (`acTL`) ->
    /// `AnimatedApng`; ZIP bytes under `.png` stay `Picture` because kind/content routing runs
    /// before this table.
    #[test]
    fn a_picture_job_is_what_the_bytes_say_rather_than_what_the_name_says() {
        use crate::formats::head::tests as sample;

        let config = AppConfig::default();
        let folder = std::env::temp_dir().join("rust-hover-preview-native-jobs");
        std::fs::create_dir_all(&folder).expect("a test folder");

        let job_of = |name: &str, bytes: &[u8]| {
            let path = folder.join(name);
            std::fs::write(&path, bytes).expect("a test file");

            job_for(&path, PreviewType::Images, &config, None)
        };

        let still_gif = [sample::gif_open(), sample::gif_frame(), vec![0x3B]].concat();
        let moving_gif = [
            sample::gif_open(),
            sample::gif_frame(),
            sample::gif_frame(),
            vec![0x3B],
        ]
        .concat();
        let moving_png = [
            sample::png_open(),
            sample::png_chunk(b"IHDR", &[0u8; 13]),
            sample::png_chunk(b"acTL", &[0u8; 8]),
            sample::png_chunk(b"IDAT", &[0]),
        ]
        .concat();

        assert_eq!(
            job_of("clip.gif", &still_gif),
            Some(NativeJob::Picture),
            "a `.gif` with one frame in it is a still, and is decoded once rather than twice"
        );
        assert_eq!(
            job_of("named-document.docx", &moving_gif),
            Some(NativeJob::AnimatedGif),
            "the file's own bytes are the answer, whatever it is called"
        );
        assert_eq!(
            job_of("frames.png", &moving_png),
            Some(NativeJob::AnimatedApng)
        );
        assert_eq!(
            job_of("not-really.png", b"PK\x03\x04the rest of a container"),
            Some(NativeJob::Picture),
            "what this table answers for a picture kind, with the kind itself decided earlier"
        );
    }
}
