//! PeaZip-listed archives: which names an installed PeaZip's tools are asked to list, and which
//! tool in the installation reads each.
//!
//! In-app readers (`src/readers/archive_listing.rs`) read zip, 7z, rar, tar and `.tar.gz` from
//! their own tables of contents and produce the same listing page for all five. Names no reader
//! here opens — `arj`, `lzh`, `cab`, `iso`, `wim`, `vhd`, `.deb`/`.rpm`, single-stream
//! `.gz`/`.bz2`/`.xz`/`.zst` and the rest of `DEFAULT_PEAZIP_EXTENSIONS` — are listed by an
//! installed PeaZip instead; without PeaZip on the machine a hover on one shows nothing.
//! XREF: `[peazip]` row `src/formats/lists/list_store.rs::PEAZIP` (defaults
//! `src/formats/lists/built_ins.rs::DEFAULT_PEAZIP_EXTENSIONS`; three `before` snapshots);
//! engines `src/engines/peazip_render.rs`; readers `src/readers/archive_listing.rs`.
//!
//! PeaZip is a frontend, not a decoder: its bundled archivers read the formats. `Backend::of`
//! routes a name by `lookup_extension` alone: most names use the console archiver
//! `res\bin\7z\7z.exe` (`-slt` technical listing, meant for a machine reader); `.arc` -> FreeArc
//! (`Arc.exe v`); `.zpaq` -> zpaq (`zpaq.exe l`, latest version of each name);
//! `zst`/`tzst`/`zstd` -> `zstd.exe -l` (7z reads `.zst` too but leaves the uncompressed size
//! blank, which is what a hover shows). `br`/`bcm`/`lpaq8` have no listing command at all:
//! single-stream tools that must be installed (`src/engines/peazip_render.rs::available_for`) but
//! start no process; the card is the member name derived from the file name
//! (`src/readers/archive_listing.rs::stream_listing`) with no size.
//!
//! What PeaZip returns is the archive's table of contents, read into the same listing shape and
//! cache as the in-app readers' (`src/readers/archive_listing.rs::{engine_listing,
//! remember_engine_listing}`) and drawn as the same page: a `.cab` is previewed like a `.zip`
//! — a list of what the file holds, not a rendering of it.
//!
//! List construction: built from what an installation's tools can be asked about, not from
//! PeaZip's advertised support. A name is here only where the console archiver's format table
//! declares a format, not a codec: LZ4/LZ5/Lizard/Fast-LZMA2 are codecs 7z can unpack inside a
//! container but cannot open a file of, and no tool beside it opens them. Brotli is here for the
//! opposite reason: the archiver refuses `.br` too, and `brotli.exe` (shipped beside it) reads
//! it.
//!
//! Deliberately absent groups:
//!
//! * Names another default list already reads: `7z`, `zip`, `rar`, `tar`, `zipx`, `jar`, `apk`,
//!   `xpi` (`[archive]`, in-app reader); `tar.gz`, `tgz` (`[archive]`, dotted entries). Bare `gz`
//!   overlaps `[archive]`'s `tar.gz` by tail, so `is_peazip_file` excludes archive-list claims
//!   and `claim_archives` runs before `claim_peazip` in `src/formats/routing.rs::CLAIMS`. `pmd`
//!   -> `[libre]` (PageMaker, not PPMd), `swf`/`flv` -> `[ffmpeg]`, `doc`/`xls`/`ppt` ->
//!   `[office]`, `cbz`/`cbr`/`cbc` -> `[ebook]`, `lit` -> `[calibre]`. GOTCHA: `vhd` is shared
//!   with `[text]` (VHDL source) and settled by bytes in `content_type` `GUARDS`
//!   (`vhdl_source_or_disk_image`), not by list exclusivity.
//! * `chm`: Calibre drew a real page for it for one build and it moved back to `[peazip]`
//!   (`PEAZIP_EXTENSIONS_BEFORE_THE_HELP_FILE`): Calibre's page takes 2-3 s where the archiver's
//!   listing is immediate, and a help file is hovered past. `chm` is the only name in this list
//!   that moved twice (`[peazip]` -> `[calibre]` -> `[peazip]`); `lit` moved out and stayed.
//! * Programs (`exe`, `dll`, `sys`, `obj`, `elf`, Mach-O, firmware capsules): 7z lists resources
//!   inside them, but a program is not an archive and an archive page for a `.dll` is unwanted.
//! * Word-shaped extensions: `img` (disk image vs camera picture), `ext`/`ext2`..`ext4`, `fat`,
//!   `ntfs`. Disk images here carry self-describing names: `iso`, `udf`, `dmg`, `vhd`, `vhdx`,
//!   `vmdk`, `vdi`, `qcow`, `qcow2`, `squashfs`, `cramfs`, `apfs`, `hfs`, `hfsx`.
//! * Split archives: only `001` is listed; the engine reads the whole archive the set was cut
//!   from from the first part.
//!
//! Nothing is bundled or linked: tools come from the user's own PeaZip installation, looked for
//! where it installs and beside `config.ini` (portable) and the app executable
//! (`src/engines/peazip_render.rs::installation_folders`). Each tool is probed separately, so a
//! portable copy carrying a few answers the names those few read and shows nothing for the rest;
//! a machine without PeaZip shows nothing for any of them.

use crate::config::config::PreviewType;
use crate::formats::content_type::{Content, Probe};
use crate::formats::{lists, text_formats};
use crate::CONFIG;
use std::path::Path;

/// Tool inside an installed PeaZip that reads a file (`src/engines/peazip_render.rs` runs it to
/// list the file).
///
/// `SevenZip` answers for every name not routed elsewhere: it reads more formats than anything
/// else PeaZip ships and has a machine-readable listing (`-slt`). The others are backends PeaZip
/// carries for formats 7z cannot open, not interchangeable with it: FreeArc and zpaq read only
/// their own format, Zstd reports the uncompressed size 7z leaves blank, and the three
/// single-stream compressors have no listing at all (`has_a_listing`).
///
/// `of` routes by extension only, never by bytes; whether the engine is asked at all is
/// `is_engine_archive` (bytes first: `Content::Kind(Peazip)` -> true, other `Kind`/`Foreign` ->
/// false, `Unknown` -> `is_peazip_file`). A renamed `.cab`/`.arj` (signature known, `content.cab`
/// claimed by `[peazip]`) is listed by SevenZip; a renamed `.arc`/`.zpaq` has no signature and no
/// list entry, so it is not asked.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum Backend {
    /// Console archiver `res\bin\7z\7z.exe`, asked with `l -slt --` for a name its format table
    /// declares.
    SevenZip,
    /// FreeArc `res\bin\arc\Arc.exe` (`v --` verbose listing) for `.arc`.
    Arc,
    /// zpaq `res\bin\zpaq\zpaq.exe` (`l`, no `--`: zpaq prints usage on `--`) listing the latest
    /// version of each name. GOTCHA: the zpaqfranz PeaZip 10.9.0 ships never returns on a
    /// non-zpaq file, so the give-up bound marks the file refused
    /// (`src/engines/peazip_render.rs::request`).
    Zpaq,
    /// Zstandard's own tool `res\bin\zstd\zstd.exe` (`-l` frame table) for `zst`/`tzst`/`zstd`:
    /// frame count and uncompressed size that the archiver leaves blank.
    Zstd,
    /// Single-stream compressors (`brotli.exe`, `quad\bcm.exe`, `lpaq\lpaq8.exe`): no listing
    /// command; the card is the derived single member and no process is started.
    Brotli,
    Bcm,
    Lpaq,
}

impl Backend {
    /// Tool that reads `path`, routed by `src/formats/text_formats.rs::lookup_extension` alone.
    ///
    /// CONTRACT: `arc` -> Arc; `zpaq` -> Zpaq; `zst`/`tzst`/`zstd` -> Zstd; `br` -> Brotli;
    /// `bcm` -> Bcm; `lpaq8` -> Lpaq; any other extension (including a user-added entry) ->
    /// SevenZip. Same lookup as the `[peazip]` list claim, so routing and gating agree on a
    /// name. XREF: `src/formats/lists/built_ins.rs::DEFAULT_PEAZIP_EXTENSIONS`.
    pub fn of(path: &Path) -> Backend {
        match text_formats::lookup_extension(path).as_deref() {
            Some("arc") => Backend::Arc,
            Some("zpaq") => Backend::Zpaq,
            Some("zst" | "tzst" | "zstd") => Backend::Zstd,
            Some("br") => Backend::Brotli,
            Some("bcm") => Backend::Bcm,
            Some("lpaq8") => Backend::Lpaq,
            _ => Backend::SevenZip,
        }
    }

    /// Relative path of this tool inside a PeaZip installation
    /// (`src/engines/peazip_render.rs::find_program` joins it to each install/portable root).
    pub fn program(self) -> &'static str {
        match self {
            Backend::SevenZip => r"res\bin\7z\7z.exe",
            Backend::Arc => r"res\bin\arc\Arc.exe",
            Backend::Zpaq => r"res\bin\zpaq\zpaq.exe",
            Backend::Zstd => r"res\bin\zstd\zstd.exe",
            Backend::Brotli => r"res\bin\brotli\brotli.exe",
            Backend::Bcm => r"res\bin\quad\bcm.exe",
            Backend::Lpaq => r"res\bin\lpaq\lpaq8.exe",
        }
    }

    /// Whether this tool has a listing command.
    ///
    /// `false` only for the three single-stream compressors: no command prints what is inside;
    /// their card is derived from the file name
    /// (`src/readers/archive_listing.rs::stream_listing`) with no process started. The tool's
    /// presence is still required (`src/engines/peazip_render.rs::available_for`), so an
    /// installation lacking it shows nothing.
    pub fn has_a_listing(self) -> bool {
        !matches!(self, Backend::Brotli | Backend::Bcm | Backend::Lpaq)
    }
}

/// Whether `[peazip]` claims `path` and this app's own archive reader does not, ignoring the
/// preview gate.
///
/// CONTRACT: false when `config.excludes(path)`; true iff `PEAZIP.claims` and NOT
/// `archive_formats::claims_in(path, ARCHIVE.entries(config))`. The archive exclusion keeps a
/// `.tar.gz` out of the engine's hands: `[peazip]` carries bare `gz` (last extension),
/// `[archive]` carries dotted `tar.gz` (whole-name tail), and `routing::claim_archives` also runs
/// before `claim_peazip` (`src/formats/routing.rs::CLAIMS`). Only the configured archive list is
/// excluded — dropping `tar.gz` from `[archive]` lets `[peazip]` claim it via `gz`.
///
/// ORDER: all checks under one `CONFIG` lock (acquired once, no nested lock); poison -> false.
/// Not a gate: the hook gate
/// (`src/shell/explorer_hook/probe_trace.rs::is_media_file_with_facts`) and
/// `src/ui/preview_window/engine_render.rs::peazip_render_is_due` ask
/// `PreviewType::Peazip::enabled`/`enabled_in` separately. Callers:
/// `src/ui/preview_window/dimensions.rs` (layout box), `is_engine_archive` Unknown arm.
pub fn is_peazip_file(path: &Path) -> bool {
    CONFIG
        .lock()
        .map(|config| {
            !config.excludes(path)
                && lists::PEAZIP.claims(path, &config)
                && !crate::formats::archive_formats::claims_in(
                    path,
                    lists::ARCHIVE.entries(&config),
                )
        })
        .unwrap_or(false)
}

/// Whether the PeaZip engine owns `path`: bytes first, name after (`is_peazip_file`).
///
/// CONTRACT: `content_type::of_reaching_config(path)` — `Content::Kind(Peazip)` -> true; any other
/// `Kind` or `Foreign` -> false; `Unknown` -> `is_peazip_file(path)` (poisoned `CONFIG` ->
/// `Unknown` -> false). Same bytes-then-name shape as
/// `src/formats/libre_formats.rs::engine_page_kind` and
/// `src/formats/magick_formats.rs::is_engine_picture`.
///
/// Not a gate: callers check `PreviewType::Peazip::enabled`/`enabled_in` separately
/// (`src/ui/preview_window/engine_render.rs::peazip_render_is_due`,
/// `src/ui/preview_window/hover_facts.rs::engine_archive`). Asked by
/// `src/engines/peazip_render.rs::request` before any listing launch. A `.cab` renamed to `.dat`
/// is true via bytes; a PNG under `.cab` is false (other kind).
/// Probe-reusing form (no `Probe::read`): `is_engine_archive_with_probe`.
pub fn is_engine_archive(path: &Path) -> bool {
    is_engine_archive_classified(path, crate::formats::content_type::of_reaching_config(path))
}

/// Probe-reusing form of `is_engine_archive`: classifies the already-read `probe` through
/// `content_type::answer(&probe, &config)` against one short `CONFIG` snapshot clone (poisoned
/// -> `Content::Unknown` -> `is_peazip_file` name fallback, matching `of_reaching_config`) —
/// zero entry reads.
///
/// CONTRACT: same answer as `is_engine_archive` for the same file and config.
/// Caller: `src/ui/preview_window/engine_render.rs::peazip_render_is_due_with_probe` from
/// `src/ui/preview_window/dimensions.rs::page_is_on_the_way_with`.
pub fn is_engine_archive_with_probe(probe: &Probe) -> bool {
    is_engine_archive_classified(probe.path(), content_of_probe(probe))
}

/// Shared body of `is_engine_archive` and `is_engine_archive_with_probe` with the content answer
/// in hand.
fn is_engine_archive_classified(path: &Path, content: Content) -> bool {
    match content {
        Content::Kind(PreviewType::Peazip) => true,
        Content::Kind(_) | Content::Foreign => false,
        Content::Unknown => is_peazip_file(path),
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

    /// Names another kind's default list claims are not in `[peazip]`: archive names this app
    /// reads itself, documents an engine draws, videos (`swf`/`flv` are `[ffmpeg]`'s), comics,
    /// PageMaker `pmd` (`[libre]`), Calibre `lit`.
    ///
    /// Asserted both ways: `claimed_elsewhere` is true (otherwise the table row is wrong) and
    /// `PEAZIP.claims` is false. The tarball case is checked against the real question
    /// (`is_peazip_file`) because the single list cannot answer it.
    #[test]
    fn holds_no_name_another_kind_already_reads() {
        let config = crate::config::config::AppConfig::default();

        let claimed_elsewhere = |path: &Path| {
            crate::formats::lists::IMAGE.claims(path, &config)
                || crate::formats::lists::VECTOR.claims(path, &config)
                || crate::formats::lists::DESIGN.claims(path, &config)
                || crate::formats::lists::FONT.claims(path, &config)
                || crate::formats::lists::LIBRE.claims(path, &config)
                || crate::formats::lists::MAGICK.claims(path, &config)
                || crate::formats::video_formats::matches_any_video_list(path, &config)
                || crate::formats::lists::ARCHIVE.claims(path, &config)
                || crate::formats::lists::OFFICE.claims(path, &config)
                || crate::formats::lists::EBOOK.claims(path, &config)
                || crate::formats::lists::CALIBRE.claims(path, &config)
                || crate::formats::lists::TEXT.claims(path, &config)
                || crate::formats::lists::NAMES.claims(path, &config)
        };

        for name in [
            "archive.zip",
            "archive.7z",
            "archive.rar",
            "archive.tar",
            "archive.tgz",
            "archive.zipx",
            "package.jar",
            "package.apk",
            "package.xpi",
            "comic.cbz",
            "document.pmd",
            "book.lit",
            "animation.swf",
            "clip.flv",
            "report.doc",
            "sheet.xls",
            "slides.ppt",
        ] {
            let path = Path::new(name);
            assert!(
                claimed_elsewhere(path),
                "`{name}` is read by another kind, so this expectation is written the wrong way round"
            );
            assert!(
                !crate::formats::lists::PEAZIP.claims(path, &config),
                "`{name}` is read by another kind, so the engine is not asked about it"
            );
        }

        // The one overlap: `[peazip]` claims `sources.tar.gz` by last extension `gz` while
        // `[archive]` claims it by dotted `tar.gz`; `is_peazip_file` excludes archive claims.
        let tarball = Path::new("sources.tar.gz");
        assert!(
            crate::formats::lists::ARCHIVE.claims(tarball, &config),
            "a tarball is the archive list's, by the dotted entry that names it"
        );
        assert!(
            crate::formats::lists::PEAZIP.claims(tarball, &config),
            "and this list names its tail, which is why the difference exists at all"
        );
        assert!(
            !is_peazip_file(tarball),
            "so the file is read here rather than handed to an engine"
        );
    }

    /// `[peazip]` default list claims the archives no reader here opens, the single-stream
    /// compressors (including `br`/`bcm`/`lpaq8`), and self-named disk images.
    #[test]
    fn holds_the_archives_no_reader_here_opens() {
        let config = crate::config::config::AppConfig::default();

        for name in [
            "backup.arj",
            "backup.arc",
            "backup.cab",
            "help.chm",
            "linux.deb",
            "linux.rpm",
            "image.iso",
            "archive.udf",
            "image.dmg",
            "image.vhd",
            "image.vhdx",
            "image.vmdk",
            "package.msi",
            "package.wim",
            "readme.gz",
            "readme.bz2",
            "readme.xz",
            "readme.zst",
            "readme.z",
            "readme.br",
            "readme.bcm",
            "readme.lpaq8",
            "backup.zpaq",
            "archive.001",
            "archive.lzh",
        ] {
            assert!(
                crate::formats::lists::PEAZIP.claims(Path::new(name), &config),
                "`{name}` is one of the engine's archives"
            );
        }
    }

    /// `Backend::of`: `.arc` -> Arc, `.zpaq` -> Zpaq, `zst`/`tzst` -> Zstd, `br`/`bcm`/`lpaq8` ->
    /// Brotli/Bcm/Lpaq; every other extension (including a user-added name) -> SevenZip.
    #[test]
    fn routes_a_name_to_the_tool_that_reads_it() {
        let routed = |name: &str| Backend::of(Path::new(name));

        assert_eq!(routed("backup.arc"), Backend::Arc);
        assert_eq!(routed("backup.zpaq"), Backend::Zpaq);
        assert_eq!(routed("notes.txt.zst"), Backend::Zstd);
        assert_eq!(routed("notes.tzst"), Backend::Zstd);
        assert_eq!(routed("notes.txt.br"), Backend::Brotli);
        assert_eq!(routed("notes.txt.bcm"), Backend::Bcm);
        assert_eq!(routed("notes.txt.lpaq8"), Backend::Lpaq);

        // Every other name, in the list or user-added, falls through to SevenZip; an unreadable
        // one fails at list time and is marked refused (`src/engines/peazip_render.rs::request`).
        for name in [
            "backup.cab",
            "system.iso",
            "readme.bz2",
            "image.vhd",
            "archive.001",
            "something-a-user-added.xyz",
        ] {
            assert_eq!(
                routed(name),
                Backend::SevenZip,
                "`{name}` is the archiver's to read"
            );
        }

        // Same lookup as list matching: `lookup_extension` lowercases, so `ZST` -> `zst` -> Zstd.
        assert_eq!(routed("notes.txt.ZST"), Backend::Zstd);
    }

    /// `has_a_listing`: false for the single-stream compressors (`Brotli`/`Bcm`/`Lpaq`), true for
    /// `SevenZip`/`Arc`/`Zpaq`/`Zstd`; every backend still names an `.exe` program path.
    #[test]
    fn knows_which_tools_have_a_listing_to_give() {
        for backend in [Backend::Brotli, Backend::Bcm, Backend::Lpaq] {
            assert!(
                !backend.has_a_listing(),
                "{backend:?} compresses one file to one stream and has nothing to print"
            );
            assert!(
                backend.program().ends_with(".exe"),
                "{backend:?} still names the tool that reads its format"
            );
        }

        for backend in [
            Backend::SevenZip,
            Backend::Arc,
            Backend::Zpaq,
            Backend::Zstd,
        ] {
            assert!(
                backend.has_a_listing(),
                "{backend:?} lists what it reads and is asked for it"
            );
        }
    }

    /// `sanitize_extension_list` (`Entries::Bare`): trims, lowercases, dedups, drops entries
    /// outside ASCII alnum + `+ - _`; `archive*.iso` has `*`/`.` and is dropped, and first-seen
    /// order is kept.
    #[test]
    fn reads_a_list_of_bare_extensions() {
        let extensions =
            crate::formats::lists::sanitize_extension_list(" .CAB , arj,,archive*.iso ,cab,msi");

        assert_eq!(extensions, vec!["cab", "arj", "msi"]);
    }

    /// `is_engine_archive`: bytes first (`of_reaching_config`), name via `is_peazip_file` only on
    /// `Content::Unknown`.
    ///
    /// Cases: cabinet (`MSCF` + 4 zero bytes) under `.dat` -> true via bytes; 7z magic under
    /// `archive.7z` -> content `Unknown` (containers are not a kind) and `[peazip]` does not claim
    /// `7z` -> false; PNG under `.cab` -> `Kind(Images)` -> false; text bytes under `.cab` ->
    /// `Unknown` + `[peazip]` claim -> true.
    #[test]
    fn asks_the_engine_about_a_file_by_its_bytes_before_its_name() {
        let folder = std::env::temp_dir().join("rust-hover-preview-peazip-engine-archive");
        std::fs::create_dir_all(&folder).expect("a test folder");

        // `cab` signature (`MSCF` + 4 zero bytes) under `.dat`: content `Kind(Peazip)` by
        // signature, name irrelevant.
        let renamed = folder.join("package.dat");
        std::fs::write(&renamed, [b'M', b'S', b'C', b'F', 0, 0, 0, 0, 0, 0, 0, 0])
            .expect("a written archive");
        assert!(
            is_engine_archive(&renamed),
            "an archive the engine reads is its to list, whatever it is called"
        );

        // 7z magic (`7z\xBC\xAF\x27\x1C`) under `archive.7z`: 7z is a container (content
        // `Unknown`), `[peazip]` does not claim it (only `[archive]` does) -> false.
        let named = folder.join("archive.7z");
        std::fs::write(&named, b"7z\xBC\xAF\x27\x1C").expect("a written file");
        assert!(
            !is_engine_archive(&named),
            "an archive this app reads itself is not one to start an engine for"
        );

        // PNG bytes under `.cab`: content `Kind(Images)` outranks the name -> false.
        let picture = folder.join("bundle.cab");
        std::fs::write(&picture, [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A])
            .expect("a written file");
        assert!(
            !is_engine_archive(&picture),
            "a file whose bytes are another kind's is not the engine's"
        );

        // Non-archive text under `.cab`: content `Unknown`, `[peazip]` claims `cab` and
        // `[archive]` does not -> true.
        std::fs::write(folder.join("backup.cab"), b"a cabinet, of a sort").expect("a written file");
        assert!(
            is_engine_archive(&folder.join("backup.cab")),
            "a name the list carries is the engine's, whatever the bytes say"
        );

        let _ = std::fs::remove_dir_all(&folder);
    }
}
