//! ImageMagick routing: engine-only picture names, and where the engine is the fallback behind
//! in-app / Windows WIC readers.
//!
//! ImageMagick opens nearly every picture ever written: its own coders plus camera raws through
//! `LibRaw` (the library behind `dcraw`). Two groups are routed to it, differing in who is asked
//! first:
//!
//! * Engine-only names (`src/formats/lists/built_ins.rs::DEFAULT_MAGICK_EXTENSIONS`): no in-app
//!   reader and no Windows WIC codec. Nothing is tried before ImageMagick; without an installed
//!   engine these show nothing.
//! * Master-list pictures (`src/formats/lists/built_ins.rs::DEFAULT_IMAGE_EXTENSIONS`): in-app
//!   readers and WIC codecs go first (`.dng`, `.nef`, `.cr3`, `.heic`, `.jxl`, `.cur`, ...);
//!   ImageMagick is second in `src/formats/routing.rs::chain` (`PreviewType::Images` ->
//!   `[Native, ImageMagick]`) and is asked only when the native/WIC read fails (e.g. a codec
//!   package is missing).
//!
//! WHY the list is sparse: every entry was read from `magick -list format` on an installed engine
//! and kept only where the registry declares read support. A name with no coder, or read through a
//! delegate the machine lacks, costs a launch that returns nothing; the engine remembers
//! refusals and developed sizes per file version for the run
//! (`src/engines/imagemagick_render.rs`, `REFUSED`, `DEVELOPED_SIZE`).
//!
//! Deliberate exclusions, not gaps:
//!
//! * Names another kind already lists, so one preview cannot have two routes: `pcx`, `pcd`,
//!   `pct`, `ras`, `wpg`, `sti` are `[libre]`; `cin` is `[ffmpeg]`; `psd` is `[design]`; `exr`,
//!   `hdr`, `dds`, `qoi` are `[image]`; `svg` is `[vector]`. Alternate spellings are separate
//!   names when the other list's reader has no filter for them: `pict` vs `pct`, `sun` vs `ras`,
//!   `pcds` vs `pcd`, `dxt1`/`dxt5` vs `dds`. GOTCHA: `pict` is kept though the installed build
//!   accepts only small QuickDraw pictures (a few dozen px) and refuses larger ones with
//!   `insufficient image data`.
//! * Fonts `pfa`, `pfb`, `dfont`: WebView2's font sanitizer accepts only OpenType + WOFF/WOFF2
//!   (`src/formats/font_formats.rs`, `DEFAULT_FONT_EXTENSIONS`); rasterizing a face with an image
//!   converter is not a font-specimen preview.
//! * Documents (`pdf`/PostScript, `xps`, `djvu`, `mvg`): pages, not pictures; they need delegates
//!   (`Ghostscript`, `DjVuLibre`, `Graphviz`) absent on measured machines. The PDF path (`[ebook]`),
//!   Calibre (`djvu`) and the render engine own pages; a user with a delegate can add the name by
//!   hand.
//! * Engine notation for images to *make*, not files to open: `xc`, `canvas`, `caption`,
//!   `gradient`, `label`, `null`, `pattern`, `plasma`, `tile`, `http`, `https`, `ftp`, `file`,
//!   `inline`, `data`, `clipboard`, `vid`, `screenshot`, `thumbnail`, `mask`, `clip`, `msvg`,
//!   `rsvg`, `dcraw`. Text lists own `txt`, `html`, `json`, `yaml`; `info`, `kernel`, `histogram`,
//!   `matte`, `uil`, `shtml`, `brf`, `cip`, `isobrl`, `isobrl6`, `ubrl`, `ubrl6`, `ashlar`,
//!   `eps2`, `eps3`, `ps2`, `ps3` are write-only shapes no reader can open.
//! * `xwd` (X11 window dump, coder `_XWD`): absent because the Windows installer's module set does
//!   not ship it, so `magick -list format` does not list it; a build that ships the coder can add
//!   the name as a normal entry.
//!
//! Raw sample dumps (`rgb`, `rgba`, `gray`, `cmyk`, ...): headerless samples whose size/sample
//! depth exists only in how the file was written, so shape comes from file length and bits per
//! pixel (`src/engines/imagemagick_render.rs::raw_sample_bits`). `raw_geometry` returns `None`
//! when length fits no known picture proportion (no launch, no preview); otherwise the engine is
//! given `-size WxH -depth 8`.
//!
//! List row: `crate::formats::lists::MAGICK` (`src/formats/lists/list_store.rs`); built-in and
//! older snapshots in `src/formats/lists/built_ins.rs::DEFAULT_MAGICK_EXTENSIONS`.

use crate::config::config::PreviewType;
use crate::formats::content_type::{Content, Probe};
use crate::formats::lists;
use crate::CONFIG;
use std::path::Path;

/// Whether ImageMagick may be asked about `path` at all: request-side predicate and fallback
/// check.
///
/// CONTRACT: `of_reaching_config` classifies content first (bytes before name):
///
/// - `Content::Kind(PreviewType::Magick)` -> `true` (bytes name an engine-only picture, e.g. SGI
///   under `.bin`);
/// - `Content::Kind(PreviewType::Images)` or `Content::Unknown` -> `true` iff
///   `wic_image::is_codec_file(path)` (extension in `src/readers/wic_image.rs::CODEC_EXTENSIONS`,
///   including raws/`cur`/`rle`) or `lists::MAGICK.claims(path, config)` under a short `CONFIG`
///   lock;
/// - any other `Content::Kind` or `Content::Foreign` -> `false`.
///
/// NOT a gate: preview callers check `PreviewType::Magick.enabled()`
/// (`src/ui/preview_window/engine_render.rs::magick_fallback_is_due`), while
/// `src/engines/imagemagick_render.rs::request` checks this predicate plus `available()`,
/// `refused()`, and returns early when `developed(path)` or `has_page(path)` already holds a
/// picture (dedupe, not a gate). Whether the engine is owed a picture is separate:
/// `is_the_only_reader` and `src/ui/preview_window/engine_render.rs::magick_render_is_due`.
/// Probe-reusing form (no `Probe::read`): `is_engine_picture_with_probe`.
pub fn is_engine_picture(path: &Path) -> bool {
    is_engine_picture_classified(path, crate::formats::content_type::of_reaching_config(path))
}

/// Probe-reusing form of `is_engine_picture`: classifies the already-read `probe` through
/// `content_type::answer(&probe, &config)` against one short `CONFIG` snapshot clone (poisoned
/// -> `Content::Unknown`, matching `of_reaching_config`) — zero entry reads.
///
/// CONTRACT: same answer as `is_engine_picture` for the same file and config.
/// Caller: `src/ui/preview_window/engine_render.rs::magick_fallback_is_due_with_probe` from
/// `magick_render_is_due_with_probe` (`src/ui/preview_window/dimensions.rs::page_is_on_the_way_with`).
pub fn is_engine_picture_with_probe(probe: &Probe) -> bool {
    is_engine_picture_classified(probe.path(), content_of_probe(probe))
}

/// Shared body of `is_engine_picture` and `is_engine_picture_with_probe` with the content answer
/// in hand.
fn is_engine_picture_classified(path: &Path, content: Content) -> bool {
    match content {
        Content::Kind(PreviewType::Magick) => true,
        // `Images`/`Unknown` can still be the engine's: a headerless raw (e.g. `.mdc`, in
        // `[magick]` but with no content signature) classifies `Unknown`, so `MAGICK.claims` is
        // checked alongside `wic_image::is_codec_file`. The content answer came from a `CONFIG`
        // snapshot with no guard held; this guard covers only the in-memory list lookup.
        Content::Kind(PreviewType::Images) | Content::Unknown => {
            crate::readers::wic_image::is_codec_file(path)
                || crate::CONFIG
                    .lock()
                    .is_ok_and(|config| lists::MAGICK.claims(path, &config))
        }
        Content::Kind(_) | Content::Foreign => false,
    }
}

/// Whether WIC answered a raw with a thumbnail frame rather than the full reading, so ImageMagick
/// should develop the picture instead.
///
/// CONTRACT: `false` unless `codecs::is_raw_extension(path)` (includes `mdc`),
/// `wic_image::dimensions(path)` returns `Some`, and `frame_is_a_thumbnail(width, height,
/// file_len)` holds (`file_len == 0` -> `false`).
///
/// WHY threshold: measured raw readings are 0.68..8.04 bytes/pixel; WIC thumbnail frames are
/// 167..1323 bytes/pixel. `width * height * 16 < length` means >16 bytes per frame pixel -> frame
/// too small to be the full reading. Deliberately loose: it only decides whether the converter is
/// asked (`magick_render_is_due`, `picture_dimensions`); the developed picture is exact.
/// Samples: Mamiya `.MEF` 144x192 from 36 MB (converter develops 4016x5344); Phase One `.IIQ`
/// 304x220 from 11 MB (develops 3658x2740).
pub fn codec_frame_is_a_thumbnail(path: &Path) -> bool {
    if !crate::formats::codecs::is_raw_extension(path) {
        return false;
    }

    let Some((width, height)) = crate::readers::wic_image::dimensions(path) else {
        return false;
    };
    let length = std::fs::metadata(path)
        .map(|metadata| metadata.len())
        .unwrap_or(0);

    frame_is_a_thumbnail(width, height, length)
}

/// Thumbnail heuristic for `codec_frame_is_a_thumbnail`: `length > 0 && width * height * 16 <
/// length`.
/// UNIT: `width`/`height` in frame pixels, `length` in file bytes; true means >16 bytes per frame
/// pixel. Private so tests can exercise the boundary without camera files.
fn frame_is_a_thumbnail(width: u32, height: u32, length: u64) -> bool {
    length > 0 && u64::from(width) * u64::from(height) * 16 < length
}

/// Whether ImageMagick is the only reader for `path` (no in-app reader or WIC codec is tried
/// first).
///
/// CONTRACT: `of_reaching_config(path)` -> `Kind(Magick)` => `true`; any other `Kind` or
/// `Foreign` => `false`; `Unknown` => `MAGICK.claims` under a short `CONFIG` lock (poisoned lock
/// => `false`). Master-list pictures (`Kind(Images)`) are never engine-only; the engine is their
/// fallback after in-app/WIC reads. Probe-reusing form (no `Probe::read`):
/// `is_the_only_reader_with_probe`.
///
/// Caller: `src/ui/preview_window/engine_render.rs::magick_render_is_due` (engine owed a picture
/// immediately).
pub fn is_the_only_reader(path: &Path) -> bool {
    is_the_only_reader_classified(path, crate::formats::content_type::of_reaching_config(path))
}

/// Probe-reusing form of `is_the_only_reader`: classifies the already-read `probe` through
/// `content_type::answer(&probe, &config)` against one short `CONFIG` snapshot clone (poisoned
/// -> `Content::Unknown`; a poisoned `CONFIG` on the later `MAGICK.claims` guard answers `false`).
///
/// CONTRACT: same answer as `is_the_only_reader` for the same file and config; zero entry reads.
/// Caller: `src/ui/preview_window/engine_render.rs::magick_render_is_due_with_probe` from
/// `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with`.
pub fn is_the_only_reader_with_probe(probe: &Probe) -> bool {
    is_the_only_reader_classified(probe.path(), content_of_probe(probe))
}

/// Shared body of `is_the_only_reader` and `is_the_only_reader_with_probe` with the content
/// answer in hand.
fn is_the_only_reader_classified(path: &Path, content: Content) -> bool {
    match content {
        Content::Kind(PreviewType::Magick) => true,
        Content::Kind(_) | Content::Foreign => false,
        Content::Unknown => CONFIG
            .lock()
            .ok()
            .is_some_and(|config| lists::MAGICK.claims(path, &config)),
    }
}

/// Classify an already-read `probe` under one `CONFIG` snapshot clone: the guard is dropped
/// before `content_type::answer` runs (`src/formats/content_type/probe.rs::of_reaching_config`
/// has the same ORDER), and a poisoned lock answers `Content::Unknown` (no lists consulted).
fn content_of_probe(probe: &Probe) -> Content {
    let Ok(config) = CONFIG.lock().map(|config| config.clone()) else {
        return Content::Unknown;
    };

    crate::formats::content_type::answer(probe, &config)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Asserts no name claimed by the checked kind lists is also in `MAGICK`.
    /// GOTCHA: the `claimed` OR-chain covers `IMAGE`, `VECTOR`, `DESIGN`, `FONT`, `LIBRE`, both
    /// video lists, `ARCHIVE`, `OFFICE`, `TEXT`, `NAMES` — not `EBOOK`, `CALIBRE`, `PEAZIP`, `F3D`
    /// or `AUDIO`. `report.pdf` (only `[ebook]`) and `picture.palm` (only `[magick]`) therefore
    /// hit `continue`; this test does not enforce the PDF exclusion and `palm` is an engine name.
    #[test]
    fn holds_no_name_another_kind_already_reads() {
        let config = crate::config::config::AppConfig::default();

        for name in [
            "photo.png",
            "photo.jpg",
            "photo.heic",
            "photo.avif",
            "photo.jxl",
            "render.exr",
            "light.hdr",
            "texture.dds",
            "still.qoi",
            "shot.tga",
            "scan.tif",
            "icon.ico",
            "drawing.svg",
            "drawing.emf",
            "print.eps",
            "report.pdf",
            "notes.txt",
            "readme.md",
            "page.html",
            "font.ttf",
            "font.otf",
            "bundle.zip",
            "animation.swf",
            "clip.mp4",
            "drawing.cdr",
            "painting.psd",
            "project.kra",
            "scan.pcx",
            "scan.pcd",
            "drawing.pct",
            "image.ras",
            "drawing.wpg",
            "sheet.sti",
            "frame.cin",
            "picture.palm",
        ] {
            let path = std::path::Path::new(name);
            let claimed = crate::formats::lists::IMAGE.claims(path, &config)
                || crate::formats::lists::VECTOR.claims(path, &config)
                || crate::formats::lists::DESIGN.claims(path, &config)
                || crate::formats::lists::FONT.claims(path, &config)
                || crate::formats::lists::LIBRE.claims(path, &config)
                || crate::formats::video_formats::matches_any_video_list(path, &config)
                || crate::formats::lists::ARCHIVE.claims(path, &config)
                || crate::formats::lists::OFFICE.claims(path, &config)
                || crate::formats::lists::TEXT.claims(path, &config)
                || crate::formats::lists::NAMES.claims(path, &config);

            if !claimed {
                continue;
            }

            assert!(
                !crate::formats::lists::MAGICK.claims(path, &config),
                "`{name}` is read by another kind, so the engine is not asked about it"
            );
        }
    }

    /// Sample engine-only names are claimed by `MAGICK`; master-list pictures (camera raws, `cur`,
    /// `rle`) are not — in-app/WIC readers run first, with ImageMagick only as the fallback behind
    /// them.
    #[test]
    fn holds_the_pictures_nothing_else_opens() {
        let config = crate::config::config::AppConfig::default();

        for name in [
            "scan.dcm",
            "frame.dpx",
            "sky.fits",
            "sky.fit",
            "sky.fts",
            "still.jp2",
            "still.j2k",
            "still.jng",
            "still.mng",
            "picture.xcf",
            "picture.sgi",
            "picture.xbm",
            "picture.xpm",
            "picture.miff",
            "picture.pfm",
            "picture.vicar",
            "picture.wbmp",
            "fax.dcx",
        ] {
            assert!(
                crate::formats::lists::MAGICK.claims(std::path::Path::new(name), &config),
                "`{name}` is one of the engine's own pictures"
            );
        }

        // Master-list WIC pictures (camera raws, `cur`, `rle`) must not be in `MAGICK`; the engine
        // is a fallback behind those readers rather than a second list owning them.
        for name in [
            "shot.nef",
            "shot.NEF",
            "shot.cr2",
            "shot.cr3",
            "shot.arw",
            "shot.dng",
            "shot.raf",
            "shot.orf",
            "shot.rw2",
            "shot.pef",
            "shot.srw",
            "shot.x3f",
            "shot.3fr",
            "shot.raw",
            "cursor.cur",
            "bitmap.rle",
        ] {
            assert!(
                !crate::formats::lists::MAGICK.claims(std::path::Path::new(name), &config),
                "`{name}` is a picture the readers of this app are asked about first"
            );
        }
    }

    /// `frame_is_a_thumbnail` boundary samples: WIC thumbnail frames (MEF, IIQ) return `true`;
    /// full-size readings return `false`; a zero-length file returns `false`.
    #[test]
    fn a_frame_far_smaller_than_its_file_is_a_thumbnail() {
        // WIC thumbnail frames measured from real raws.
        assert!(frame_is_a_thumbnail(144, 192, 36_575_308), "Mamiya .MEF");
        assert!(frame_is_a_thumbnail(304, 220, 11_172_571), "Phase One .IIQ");

        // Full-size readings (bytes/pixel ~0.68..8.04); the 7968x5320 sample is a Sony `.ARQ` at
        // ~8 bytes/pixel, closest to the threshold, and must stay `false`.
        for (width, height, length) in [
            (3407u32, 2271u32, 5_273_174u64),
            (3040, 2024, 9_958_994),
            (4096, 4096, 22_810_624),
            (7968, 5320, 340_873_216),
        ] {
            assert!(
                !frame_is_a_thumbnail(width, height, length),
                "{width}x{height} of {length} bytes is the reading"
            );
        }

        assert!(!frame_is_a_thumbnail(4, 3, 0), "a file with no length");
    }

    /// `lists::sanitize_extension_list` (`Entries::Bare`): trims, lowercases, strips leading dots,
    /// drops empty/invalid (`*.raw`) and duplicate (`nef`) entries.
    #[test]
    fn reads_a_list_of_bare_extensions() {
        let extensions =
            crate::formats::lists::sanitize_extension_list(" .NEF , cr2,,*.raw ,nef,3fr");

        assert_eq!(extensions, vec!["nef", "cr2", "3fr"]);
    }

    /// End-to-end `is_engine_picture` cases in a temp folder:
    ///
    /// - SGI header bytes under `.bin` -> content `Kind(Magick)` -> `true`;
    /// - PNG header under `.png` -> not codec file, not `MAGICK` -> `false`;
    /// - headerless `.nef` -> `Unknown` -> `true` via `wic_image::is_codec_file` (`nef` is a WIC
    ///   raw extension, `[image]` list, not `MAGICK`);
    /// - headerless `.mdc` -> `Unknown` -> `true` via `MAGICK.claims` (`mdc` is in `[magick]` and
    ///   not in `CODEC_EXTENSIONS`).
    #[test]
    fn asks_the_engine_about_a_file_by_its_bytes_before_its_name() {
        let folder = std::env::temp_dir().join("rust-hover-preview-magick-engine-picture");
        std::fs::create_dir_all(&folder).expect("a test folder");

        // Header-only SGI sample: `01 DA` magic plus storage/depth bytes.
        let renamed = folder.join("artwork.bin");
        std::fs::write(&renamed, [0x01, 0xDA, 0x00, 0x02, 0x00, 0x03, 0x06, 0x40])
            .expect("a written picture");
        assert!(
            is_engine_picture(&renamed),
            "a picture the engine reads is its to develop, whatever it is called"
        );

        // A PNG signature under `.png`: this app's picture, not the engine's.
        let named = folder.join("artwork.png");
        std::fs::write(&named, [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A])
            .expect("a written picture");
        assert!(
            !is_engine_picture(&named),
            "a picture this app decodes itself is not one to start an engine for"
        );

        // Name fallbacks for headerless content (`Unknown`): `.nef` is a WIC raw extension
        // (`CODEC_EXTENSIONS`); `.mdc` is claimed by `MAGICK` only (not in `CODEC_EXTENSIONS`).
        std::fs::write(folder.join("shot.nef"), b"a raw, of a sort").expect("a written file");
        assert!(
            is_engine_picture(&folder.join("shot.nef")),
            "a name the list carries is the engine's, whatever the bytes say"
        );
        std::fs::write(folder.join("scan.mdc"), b"a raw, of a sort").expect("a written file");
        assert!(
            is_engine_picture(&folder.join("scan.mdc")),
            "and so is one no codec claims, since the list is all that is known about it"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }
}
