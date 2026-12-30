//! What this app can name from the front of a file where the `infer` crate cannot: one
//! `SIGNATURES` table of name lists plus byte probes, turned into a kind by
//! `src/formats/content_type/probe.rs::classify`.
//!
//! XREF: byte predicates live in `src/formats/content_type/matchers.rs`; the lookup tiers and
//! their ORDER are documented in `src/formats/content_type/probe.rs`.

use super::matchers::*;

/// One format this app can name from the front of a file: the names its kind is looked up
/// by, and the byte probe that recognizes it.
pub(super) struct Signature {
    /// Names the format answers with (e.g. `mkv`/`webm`, `ts`/`m2ts`).
    ///
    /// CONTRACT: `src/formats/content_type/probe.rs::classify` compares these
    /// case-insensitively with the file's own extension — a match means bytes and name agree
    /// -> `Content::Unknown` and the name's lists decide; on disagreement it takes the first
    /// name any list claims (`routing::kind_of_content_name`). No name claimed ->
    /// `Content::Foreign`.
    pub(super) names: &'static [&'static str],
    /// How the front of a file is read as this format.
    matches: Matcher,
}

/// How one of the formats below is recognized.
enum Matcher {
    /// Byte predicate (`fn(&[u8]) -> bool`) run over the probe window.
    ///
    /// Named predicates (anything past an inline literal) live in
    /// `src/formats/content_type/matchers.rs`, not below the table.
    Test(fn(&[u8]) -> bool),
    /// ZIP package whose first local header is a stored `mimetype` entry at fixed offsets
    /// 30 (name) / 38 (content): OpenDocument, StarOffice XML, Krita. The declaration is the
    /// document's own type rather than the box's, which lets a package be named without
    /// breaking the rule that a container is not a kind.
    ///
    /// INVARIANT: `src/formats/content_type/matchers.rs::is_declared_package` also requires
    /// the byte after the MIME string to be `P` (next local header `PK\x03\x04`), so a
    /// prefix subtype (`...graphics-template`) cannot match a shorter type (`...graphics`).
    Package(&'static [u8]),
}

impl Signature {
    /// Whether the front of a file is this format.
    pub(super) fn matches(&self, probe: &[u8]) -> bool {
        match self.matches {
            Matcher::Test(test) => test(probe),
            Matcher::Package(mime) => is_declared_package(probe, mime),
        }
    }
}

/// Formats the common `infer` table lacks (or matches narrower than the engine lists need),
/// tested by this app's own byte probes.
///
/// Scope: names the engine lists carry that `infer` has no signature for, minus the three
/// kinds deliberately absent below, so content decides a file's kind whichever engine the
/// file belongs to. Predicates are literal magics, start code + codec header, or a shape
/// check (exact bytes in `matchers.rs`).
///
/// Three kinds of name are deliberately NOT here:
/// * Containers that say nothing about themselves: zip, OLE compound file, gzip — one answer
///   whatever document they hold (iWork, `.doc`, `.gnumeric`), so the name decides.
///   Exception: ZIP packages declaring their MIME type at a fixed offset (`Matcher::Package`).
/// * Formats whose signature is their own text — SVG, flat OpenDocument (`fodg`/`fodp`/`fodt`),
///   Visio `.vdx` — which a prefix match would steal from ordinary text/XML. SVG is answered
///   by its list name; flat ODF/`.vdx` are in `src/formats/content_type/probe.rs::KIND_BY_NAME`
///   (Libre by name). A text format with a marker no text list claims — SYLK `ID;P`, DXF
///   section code — is the exception and is probed here.
/// * Names no head can tell: `tga` (marker is a footer at EOF), `flm` (magic 36 bytes before
///   EOF), `mvi`/`mxg` (no FFmpeg probe), `psp`/`vw` (no registered demuxer), `cin` (demuxer
///   removed). Each keeps its pre-table answer: the name.
pub(super) const SIGNATURES: &[Signature] = &[
    // ------------------------------------------------------------------------- pictures
    // DirectDraw Surface: `DDS ` at 0 and LE header size 124 (`0x7C`) at 4.
    Signature {
        names: &["dds", "dxt1", "dxt5"],
        matches: Matcher::Test(is_dds_surface),
    },
    // OpenEXR: magic `76 2F 31 01` (LE u32 20000630, the format version).
    Signature {
        names: &["exr"],
        matches: Matcher::Test(is_openexr),
    },
    // Radiance HDR: `#?RADIANCE` or the legacy `#?RGBE` spelling at 0.
    Signature {
        names: &["hdr"],
        matches: Matcher::Test(is_radiance_picture),
    },
    Signature {
        names: &["ff"],
        matches: Matcher::Test(|probe| starts_with(probe, b"farbfeld")),
    },
    Signature {
        names: &["qoi"],
        matches: Matcher::Test(|probe| starts_with(probe, b"qoif")),
    },
    // Netpbm family in one entry: `P1`..`P6`, an ASCII whitespace byte, then a digit at byte 3
    // (first digit of the size; the two-byte magic alone is too weak), or PAM `P7\n` whose first
    // 256 bytes contain `WIDTH`, `HEIGHT` and `ENDHDR`.
    Signature {
        names: &["pam", "pbm", "pgm", "pnm", "ppm"],
        matches: Matcher::Test(is_netpbm),
    },
    // Kodak Photo CD: `PCD_IPI` at 2048 (padded image pac header), or `PCD_OPA` at 0 for the
    // overview pac.
    Signature {
        names: &["pcd", "pcds"],
        matches: Matcher::Test(is_photo_cd),
    },
    Signature {
        names: &["pcx"],
        matches: Matcher::Test(is_pcx),
    },
    Signature {
        names: &["ras", "sun"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0x59, 0xA6, 0x6A, 0x95])),
    },
    // QuickDraw PICT: version opcode at 522 (the file carries a 512-byte header before it) —
    // `00 11 02 FF` (v2) or `11 01` (v1).
    Signature {
        names: &["pct", "pict"],
        matches: Matcher::Test(is_quickdraw_pict),
    },
    // ------------------------------------------------- pictures an engine develops
    // Formats the ImageMagick engine reads that nothing else opens and this app's tables do
    // not carry: literal head checks only. A format whose head says nothing, or collides with
    // another format's, is answered by name in `src/formats/magick_formats.rs` instead.
    //
    // Camera raws are not in this block: TIFF-based raws are answered by name via
    // `src/formats/content_type/matchers.rs::names_the_container_of_a_raw`; the non-TIFF
    // containers (Olympus `orf`, Panasonic `rw2`, Fuji `raf`, Sigma `x3f`, old Canon `crw`)
    // have their own entries below.
    //
    // Four names are deliberately absent because their head is nothing to ask about:
    // `xbm`/`xpm` are C source (a user can add them to the text list), `wbmp` is 4 bytes any
    // tiny picture could write, and `cur` (icon header with a 2 in place of ico's 1) shares
    // `00 00 02 00` with Lotus `.wk1` (`00 00 02 00 06 04`) — a signature would steal a `.wk1`
    // from the render engine, a bad trade for a picture nobody hovers.
    //
    // JPEG 2000 (`j2c`,`j2k`,`jp2`,`jpc`,`jpm`,`jpt`): JP2 signature box content `jP  ` + CR/LF
    // + 0x87 + LF at 4..12, or raw codestream marker `FF 4F FF 51` at 0.
    Signature {
        names: &["j2c", "j2k", "jp2", "jpc", "jpm", "jpt"],
        matches: Matcher::Test(is_jpeg2000),
    },
    // PNG-family signatures: JNG (`8B 4A 4E 47 0D 0A 1A 0A`) is a JPEG datastream with alpha;
    // MNG (`8A 4D 4E 47 0D 0A 1A 0A`) is a multi-image/PNG-animation stream.
    Signature {
        names: &["jng"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, &[0x8B, b'J', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A])
        }),
    },
    Signature {
        names: &["mng"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, &[0x8A, b'M', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A])
        }),
    },
    // GIMP XCF: starts with `gimp xcf ` (program name, then the format version letter).
    Signature {
        names: &["xcf"],
        matches: Matcher::Test(|probe| starts_with(probe, b"gimp xcf ")),
    },
    // ImageMagick MIFF: header text starts with `id=ImageMagick`.
    Signature {
        names: &["miff"],
        matches: Matcher::Test(|probe| starts_with(probe, b"id=ImageMagick")),
    },
    // Kodak/SMPTE DPX film frame: `SDPX` (big-endian) or `XPDS` (little-endian) at 0.
    Signature {
        names: &["dpx"],
        matches: Matcher::Test(|probe| starts_with(probe, b"SDPX") || starts_with(probe, b"XPDS")),
    },
    // FITS: 80-byte ASCII cards; probe starts with `SIMPLE  =` and contains `BITPIX` anywhere.
    Signature {
        names: &["fit", "fits", "fts"],
        matches: Matcher::Test(is_fits),
    },
    // Silicon Graphics image: magic `01 DA` (BE) or `DA 01` (LE), storage byte 2 in {0,1},
    // bytes-per-channel byte 3 in {1,2}.
    Signature {
        names: &["sgi"],
        matches: Matcher::Test(is_silicon_graphics),
    },
    // DICOM: 128-byte preamble (any bytes) then `DICM` at 128.
    Signature {
        names: &["dcm"],
        matches: Matcher::Test(|probe| at(probe, 128, b"DICM")),
    },
    // Multi-page Paintbrush (DCX): LE `0x3ADE68B1` at 0, bytes `B1 68 DE 3A`.
    Signature {
        names: &["dcx"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0xB1, 0x68, 0xDE, 0x3A])),
    },
    // Portable float map: `P` + `F`/`f` + `\n`, then an ASCII digit at byte 3 (a Netpbm-style
    // header with a scale rather than a max).
    Signature {
        names: &["pfm"],
        matches: Matcher::Test(|probe| {
            matches!(probe.get(0..3), Some([b'P', b'F' | b'f', b'\n']))
                && probe.get(3).is_some_and(|byte| byte.is_ascii_digit())
        }),
    },
    // JPL VICAR planetary image: header starts with `LBLSIZE=` (the header names its own
    // length).
    Signature {
        names: &["vicar"],
        matches: Matcher::Test(|probe| starts_with(probe, b"LBLSIZE=")),
    },
    // Camera raws that are not plain TIFFs: Olympus/Panasonic (`orf`/`rw2`) replace the TIFF
    // version with vendor magic (`IIRO`, `MMOR`, `IIRS`, `IIU\0`); Fuji (`raf`), Sigma (`x3f`)
    // and old Canon (`crw`) say what they are in their first bytes.
    Signature {
        names: &["orf", "rw2"],
        matches: Matcher::Test(is_raw_tiff_variant),
    },
    Signature {
        names: &["raf"],
        matches: Matcher::Test(|probe| starts_with(probe, b"FUJIFILMCCD-RAW")),
    },
    Signature {
        names: &["x3f"],
        matches: Matcher::Test(|probe| starts_with(probe, b"FOVb")),
    },
    Signature {
        names: &["crw"],
        matches: Matcher::Test(|probe| at(probe, 6, b"HEAPCCDR")),
    },
    // ---------------------------------------------------- archives an engine lists
    // Formats the PeaZip engine reads that nothing else opens and this app has no reader of
    // its own for (`src/formats/peazip_formats.rs`). Literal head checks only; a format whose
    // head says nothing, or whose marker sits past the read window, falls back to its name.
    //
    // Three kinds are deliberately NOT here:
    // * gzip (`1F 8B`): a tarball's content is a gzip stream, so a `gz` signature would claim
    //   every `.tgz` as PeaZip instead of letting the archive list (`[archive]`, `.tgz`) read
    //   it in-process; left to the name.
    // * iso/udf: markers sit 32 KiB in (`CD001` at 32769, UDF descriptor at 32768) and a hover
    //   reads only the first `PROBE_BYTES` (4096) bytes; left to the name (see `TODO.md`).
    // * `.lzma` and split-archive `.001`: no marker at all (raw compressed stream / first
    //   slice of a file), so the name decides.
    //
    // Unix `ar` archive (`ar`, `deb`, `udeb`): starts with `!<arch>\n`, the 8 bytes every one
    // of them opens with.
    Signature {
        names: &["ar", "deb", "udeb"],
        matches: Matcher::Test(|probe| starts_with(probe, b"!<arch>\n")),
    },
    // ARJ: magic `60 EA` at 0 and LE header length at 2 in `10..=4096` (the bound rejects files
    // that merely start with the two magic bytes).
    Signature {
        names: &["arj"],
        matches: Matcher::Test(is_arj_archive),
    },
    // Cabinet: `MSCF` + four zero bytes (`MSCF\0\0\0\0`) at 0.
    Signature {
        names: &["cab"],
        matches: Matcher::Test(|probe| starts_with(probe, b"MSCF\x00\x00\x00\x00")),
    },
    // Compiled HTML help: `ITSF` + version word 3 at 4..8 + the fixed `0x60` word at 8..12
    // (both constants of the format).
    Signature {
        names: &["chm"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, b"ITSF\x03\x00\x00\x00") && at(probe, 8, &[0x60, 0x00, 0x00, 0x00])
        }),
    },
    // cpio: three ASCII magics `070701` (newc), `070702` (crc), `070707` (odc), or the old
    // binary `C7 71` in either byte order.
    Signature {
        names: &["cpio"],
        matches: Matcher::Test(is_cpio_archive),
    },
    // LHA: `-lh` at 2..5 (bytes 0..2 are header size + checksum) and an ASCII level digit at
    // byte 5.
    Signature {
        names: &["lha", "lzh"],
        matches: Matcher::Test(is_lha_archive),
    },
    // RPM package: magic `ED AB EE DB` at 0.
    Signature {
        names: &["rpm"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0xED, 0xAB, 0xEE, 0xDB])),
    },
    // Apple xar container (`pkg` installer, `xip` signed package, `xar` archive): starts with
    // `xar!`.
    Signature {
        names: &["pkg", "xar", "xip"],
        matches: Matcher::Test(|probe| starts_with(probe, b"xar!")),
    },
    // Windows imaging format, shared by `wim`, `esd` and `swm`: `MSWIM` + three zero bytes.
    Signature {
        names: &["esd", "swm", "wim"],
        matches: Matcher::Test(|probe| starts_with(probe, b"MSWIM\x00\x00\x00")),
    },
    // SquashFS: magic `hsqs`, `sqsh`, `shsq` or `qshs` at 0 (the four byte orders).
    Signature {
        names: &["squashfs"],
        matches: Matcher::Test(is_squashfs),
    },
    // Single-stream compressors that name themselves at the front: bzip2 (`BZh` + block size
    // digit `1..=9`), xz (`FD 37 7A 58 5A 00` = `FD 7zXZ 00`), compress `.z` (`1F 9D`). A
    // `.lzma` and gzip have nothing to ask (see the note above).
    Signature {
        names: &["bzip2", "bz2"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, b"BZh")
                && probe
                    .get(3)
                    .is_some_and(|level| (b'1'..=b'9').contains(level))
        }),
    },
    Signature {
        names: &["xz"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0xFD, b'7', b'z', b'X', b'Z', 0x00])),
    },
    Signature {
        names: &["z"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0x1F, 0x9D])),
    },
    // Zstandard stream: LE frame magic `28 B5 2F FD`.
    Signature {
        names: &["zst"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0x28, 0xB5, 0x2F, 0xFD])),
    },
    // Disk images naming themselves at the front: macOS `dmg` (`koly` + `00 00 00 04` at 4),
    // Virtual PC `vhd` (`conectix`), Hyper-V `vhdx` (`vhdxfile`), VMware `vmdk` (`KDMV`; its
    // descriptor is a text file, its split extents start with this).
    Signature {
        names: &["dmg"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, b"koly") && at(probe, 4, &[0x00, 0x00, 0x00, 0x04])
        }),
    },
    Signature {
        names: &["vhd"],
        matches: Matcher::Test(|probe| starts_with(probe, b"conectix")),
    },
    Signature {
        names: &["vhdx"],
        matches: Matcher::Test(|probe| starts_with(probe, b"vhdxfile")),
    },
    Signature {
        names: &["vmdk"],
        matches: Matcher::Test(|probe| starts_with(probe, b"KDMV")),
    },
    // QEMU qcow/qcow2: `QFI\xFB` at 0.
    Signature {
        names: &["qcow", "qcow2"],
        matches: Matcher::Test(|probe| starts_with(probe, b"QFI\xFB")),
    },
    // VirtualBox VDI: magic `7F 10 DA BE` at 64.
    Signature {
        names: &["vdi"],
        matches: Matcher::Test(|probe| at(probe, 64, &[0x7F, 0x10, 0xDA, 0xBE])),
    },
    // APFS container: `NXSB` at 32.
    Signature {
        names: &["apfs"],
        matches: Matcher::Test(|probe| at(probe, 32, b"NXSB")),
    },
    // HFS/HFSX volume: `BD` at 1024 and `H+` (HFS) or `HX` (HFSX) at 1026.
    Signature {
        names: &["hfs", "hfsx"],
        matches: Matcher::Test(is_hfs_volume),
    },
    // CramFS: `Compressed ROMFS` at 16 (the older header names itself in words).
    Signature {
        names: &["cramfs"],
        matches: Matcher::Test(|probe| at(probe, 16, b"Compressed ROMFS")),
    },
    // ------------------------------------------------------------------------ drawings
    // Windows' two metafiles; neither is decoded here, both are replayed by the drawing layer.
    // EMF: record type 1 at 0, ` EMF` at 40, version `00 00 01 00` at 44, LE header size >= 88
    // at 4. WMF: placeable key `D7 CD C6 9A` at 0, or bare `mtType` 1|2 at 0 with header-size
    // word 9 at 2..4.
    Signature {
        names: &["emf"],
        matches: Matcher::Test(is_enhanced_metafile),
    },
    Signature {
        names: &["wmf"],
        matches: Matcher::Test(is_windows_metafile),
    },
    // ----------------------------------------------------------------------- documents
    // Text602: starts with `@CT ` (4 bytes).
    Signature {
        names: &["602"],
        matches: Matcher::Test(|probe| starts_with(probe, b"@CT ")),
    },
    // CorelDRAW CDR: `RIFF`/`RIFX` at 0, form-type bytes 8..11 equal `CDR` case-insensitively
    // (the 4th byte, the version letter, is not compared).
    Signature {
        names: &["cdr"],
        matches: Matcher::Test(|probe| is_riff_form(probe, b"CDR")),
    },
    // Corel CMX presentations: same RIFF form test with `CMX`.
    Signature {
        names: &["cmx"],
        matches: Matcher::Test(|probe| is_riff_form(probe, b"CMX")),
    },
    // Computer Graphics Metafile: clear text `BEGMF` at 0, or binary BEGIN METAFILE (BE u16
    // at 0 with top 11 bits `0x0020`, low 5 bits = parameter length).
    Signature {
        names: &["cgm"],
        matches: Matcher::Test(is_cgm),
    },
    // ClarisWorks: version byte 1..=6 at 0 and `BOBO` or `CWKJ` at 4..8.
    Signature {
        names: &["cwk"],
        matches: Matcher::Test(is_clarisworks),
    },
    // dBASE table (no magic): version byte at 0 in 17 registered values, month 2 in 1..=12,
    // day 3 in 1..=31, LE u16 header length at 8 >= `0x21`, byte 27 == 0.
    Signature {
        names: &["dbf"],
        matches: Matcher::Test(is_dbase_table),
    },
    // AutoCAD DXF: binary sentinel `AutoCAD Binary DXF` at 0, or ASCII delegation to
    // `src/formats/model_formats.rs::ascii_dxf` (optional UTF-8 BOM, up to 4 spaces/tabs,
    // `0\r\nSECTION` or `0\nSECTION`).
    Signature {
        names: &["dxf"],
        matches: Matcher::Test(is_dxf),
    },
    // Hangul HWP (the version writing its own name at the front; later versions are OLE
    // compound files and fall to the name): starts with `HWP Document File`.
    Signature {
        names: &["hwp"],
        matches: Matcher::Test(|probe| starts_with(probe, b"HWP Document File")),
    },
    Signature {
        names: &["lwp"],
        matches: Matcher::Test(|probe| starts_with(probe, b"WordPro")),
    },
    // OS/2 metafile: `D3 A8 A8` (begin-document structured field) at 2.
    Signature {
        names: &["met"],
        matches: Matcher::Test(|probe| at(probe, 2, &[0xD3, 0xA8, 0xA8])),
    },
    // PageMaker 6: `FF 99` or `99 FF` at 6 and version `00 06` at 110 (`pmd` below uses
    // `32 06`).
    Signature {
        names: &["pm6"],
        matches: Matcher::Test(|probe| is_pagemaker(probe, &[0x00, 0x06])),
    },
    Signature {
        names: &["pmd"],
        matches: Matcher::Test(|probe| is_pagemaker(probe, &[0x32, 0x06])),
    },
    // StarView metafile: starts with `VCLMTF`.
    Signature {
        names: &["svm"],
        matches: Matcher::Test(|probe| starts_with(probe, b"VCLMTF")),
    },
    // SYLK spreadsheet: identifier record `ID;P` at 0.
    Signature {
        names: &["slk"],
        matches: Matcher::Test(|probe| starts_with(probe, b"ID;P")),
    },
    // WordPerfect container: `FFWPC` at 0, product byte `01` at 8, file-type byte at 9 =
    // 10 docs (`wpd`), 22 drawings (`wpg`).
    Signature {
        names: &["wpd"],
        matches: Matcher::Test(|probe| is_wordperfect(probe, 10)),
    },
    Signature {
        names: &["wpg"],
        matches: Matcher::Test(|probe| is_wordperfect(probe, 22)),
    },
    // Microsoft Works document (pre-OLE versions): `01 FE` at 0 and at byte 20 `D0 02` or
    // `C4 02`. GOTCHA: Kingsoft's office suite also writes `.wps`, so the header is asked
    // rather than trusting the name.
    Signature {
        names: &["wps"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, &[0x01, 0xFE])
                && (at(probe, 20, &[0xD0, 0x02]) || at(probe, 20, &[0xC4, 0x02]))
        }),
    },
    // Windows Write (own format, not OLE): `31 BE 00 00` at 0.
    Signature {
        names: &["wri"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x31, 0xBE, 0x00, 0x00])),
    },
    // Word for Macintosh: byte 0 `FE`, byte 1 in {`32`, `34`, `37`}, bytes 4..8 zero.
    Signature {
        names: &["mcw"],
        matches: Matcher::Test(|probe| {
            matches!(probe.first(), Some(0xFE))
                && matches!(probe.get(1), Some(0x32 | 0x34 | 0x37))
                && at(probe, 4, &[0x00, 0x00, 0x00, 0x00])
        }),
    },
    // Flat BIFF workbook: BOF record `09 08 08 00 00 05` at 0 (Excel 5.0/95 and workspace
    // files). Asked by bytes because the Office tier only accepts OLE/OOXML containers
    // (`src/formats/office_formats.rs::container_kind`), so the name alone would route it to
    // an engine that rejects it.
    Signature {
        names: &["xlw"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x09, 0x08, 0x08, 0x00, 0x00, 0x05])),
    },
    // Pre-ODS spreadsheets: Lotus 1-2-3 (`123`, `wk1`, `wk3`, `wk4`) and Quattro Pro (`wb2`,
    // `wq1`, `wq2`). Two 4-byte prefixes — `00 00 1A 00` for `123`/`wk3`/`wk4`, `00 00 02 00`
    // for `wk1`/`wb2`/`wq1`/`wq2` — and the revision bytes at 4..6 tell them apart; `.wks` is
    // shared with Microsoft Works and has its own entry below.
    Signature {
        names: &["123"],
        matches: Matcher::Test(|probe| {
            at(probe, 0, &[0x00, 0x00, 0x1A, 0x00])
                && matches!(probe.get(4..6), Some([0x03, 0x10] | [0x05, 0x10]))
        }),
    },
    Signature {
        names: &["wk3"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x00, 0x00, 0x1A, 0x00, 0x00, 0x10])),
    },
    Signature {
        names: &["wk4"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x00, 0x00, 0x1A, 0x00, 0x02, 0x10])),
    },
    Signature {
        names: &["wk1"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x00, 0x00, 0x02, 0x00, 0x06, 0x04])),
    },
    // `.wks` is two formats — first Lotus 1-2-3 (`00 00 02 00 04 04`) and Microsoft Works
    // (`FF 00 02`) — so both are asked; the name is all they share.
    Signature {
        names: &["wks"],
        matches: Matcher::Test(|probe| {
            at(probe, 0, &[0x00, 0x00, 0x02, 0x00, 0x04, 0x04]) || at(probe, 0, &[0xFF, 0x00, 0x02])
        }),
    },
    Signature {
        names: &["wb2"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x00, 0x00, 0x02, 0x00, 0x02, 0x10])),
    },
    Signature {
        names: &["wq1"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x00, 0x00, 0x02, 0x00, 0x20, 0x51])),
    },
    Signature {
        names: &["wq2"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x00, 0x00, 0x02, 0x00, 0x21, 0x51])),
    },
    // ZIP packages declaring their type in the first local header (`Matcher::Package`,
    // `matchers::is_declared_package`): OpenDocument, StarOffice XML and Krita (`kra`) MIME
    // types. A plain zip is not a kind; the declaration is what makes a renamed package
    // answerable.
    Signature {
        names: &["odb"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.database"),
    },
    Signature {
        names: &["odb"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.base"),
    },
    Signature {
        names: &["odc"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.chart"),
    },
    Signature {
        names: &["odf"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.formula"),
    },
    Signature {
        names: &["odg"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.graphics"),
    },
    Signature {
        names: &["odm"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.text-master"),
    },
    Signature {
        names: &["otg"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.graphics-template"),
    },
    Signature {
        names: &["oth"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.text-web"),
    },
    Signature {
        names: &["otm"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.text-master-template"),
    },
    Signature {
        names: &["otp"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.presentation-template"),
    },
    Signature {
        names: &["ots"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.spreadsheet-template"),
    },
    Signature {
        names: &["ott"],
        matches: Matcher::Package(b"application/vnd.oasis.opendocument.text-template"),
    },
    Signature {
        names: &["sxd"],
        matches: Matcher::Package(b"application/vnd.sun.xml.draw"),
    },
    Signature {
        names: &["sxg"],
        matches: Matcher::Package(b"application/vnd.sun.xml.writer.global"),
    },
    Signature {
        names: &["sxi"],
        matches: Matcher::Package(b"application/vnd.sun.xml.impress"),
    },
    Signature {
        names: &["sxm"],
        matches: Matcher::Package(b"application/vnd.sun.xml.math"),
    },
    Signature {
        names: &["sxw"],
        matches: Matcher::Package(b"application/vnd.sun.xml.writer"),
    },
    Signature {
        names: &["stc"],
        matches: Matcher::Package(b"application/vnd.sun.xml.calc.template"),
    },
    Signature {
        names: &["std"],
        matches: Matcher::Package(b"application/vnd.sun.xml.draw.template"),
    },
    Signature {
        names: &["sti"],
        matches: Matcher::Package(b"application/vnd.sun.xml.impress.template"),
    },
    Signature {
        names: &["stw"],
        matches: Matcher::Package(b"application/vnd.sun.xml.writer.template"),
    },
    // Krita project: same package declaration (`application/x-krita`).
    Signature {
        names: &["kra"],
        matches: Matcher::Package(b"application/x-krita"),
    },
    // --------------------------------------------------------------------------- ebooks
    // Ebooks the ebook engine reads that declare themselves in their own bytes: literal head
    // checks only; a book whose head says nothing falls back to its name
    // (`src/formats/calibre_formats.rs`).
    //
    // Three kinds of name are deliberately NOT here:
    // * EPUB: a zip declaring `application/epub+zip` (the `Matcher::Package` entry below).
    //   `[calibre]` is the only list claiming `epub` (`DEFAULT_CALIBRE_EXTENSIONS`), so a
    //   `.zip` carrying the declaration classifies as Calibre; without it a zip is no kind.
    // * PalmDoc `.prc`/`.pdb`: the PalmDatabase header cannot tell an AportisDoc/PalmDoc from
    //   another Palm database, so the name decides — `.pdb` goes through the GUARD in
    //   `src/formats/content_type/probe.rs::GUARDS` (`matchers::palm_ebook_or_program_database`
    //   -> Libre), `.prc` is Calibre's. Mobipocket (entry below, `is_mobipocket`) is caught by
    //   its `BOOK`/`MOBI` identifiers first -> Calibre.
    // * `snb`, `tcr`, `pml`, `htmlz` have no head to ask: `snb` is SQLite (every app's state
    //   container), `tcr`/`pml` are text with a marker too weak to trust, `htmlz` is a zip.
    //   All four are answered by name (`probe.rs::KIND_BY_NAME` ebooks).
    //
    // Mobipocket/Kindle family: Palm database header with type `BOOK` at 60, creator `MOBI` at
    // 64 and BE record count at 76 > 0 (`is_mobipocket`). One signature covers `azw`, `azw3`,
    // `azw4`, `mobi`, `prc` and separates them from the non-Mobipocket Palm ebook above.
    Signature {
        names: &["azw", "azw3", "azw4", "mobi", "prc"],
        matches: Matcher::Test(is_mobipocket),
    },
    // EPUB: same package declaration shape as the OpenDocuments above (`application/epub+zip`).
    Signature {
        names: &["epub"],
        matches: Matcher::Package(b"application/epub+zip"),
    },
    // FictionBook: optional UTF-8 BOM, then `<?xml` at start and `<FictionBook` anywhere in the
    // probe (both required: `<?xml` alone is any XML file). No text list claims `fb2`.
    Signature {
        names: &["fb2"],
        matches: Matcher::Test(is_fictionbook),
    },
    // DjVu: `AT&TFORM` at 0 and form type at 8..12 — `DJVU` (single page), `DJVM` (multi-page),
    // `DJVI` (included page).
    Signature {
        names: &["djvu"],
        matches: Matcher::Test(is_djvu),
    },
    // Sony BBeB/LRF ebook: `L\0R\0F\0\0\0` at 0.
    Signature {
        names: &["lrf"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, &[b'L', 0x00, b'R', 0x00, b'F', 0x00, 0x00, 0x00])
        }),
    },
    // -------------------------------------------------------------------------- sounds
    // M4B audiobook: `ftypM4B` at 4. `infer`'s `is_m4a` catches only `ftyp` + `M4A` at 8..11
    // (or `M4A ` at 0), so without this entry `ftypM4B` would fall to the generic `ftyp` video
    // entry below and be classified as video.
    Signature {
        names: &["m4b", "m4a"],
        matches: Matcher::Test(|probe| at(probe, 4, b"ftypM4B")),
    },
    // -------------------------------------------------------------------------- videos
    // ISO base media `ftyp` boxes (fourcc at 4):
    // * `cr3` (Canon raw) is an `ftyp` whose brand is `crx ` at offset 8, 16, 20 or 24; checked
    //   BEFORE the generic entry below so a raw is answered as a picture, not handed to the
    //   player.
    // * Generic entry below: any `ftyp` at 4 -> `3gp`/`3g2`/`3gpp`/`ismv`/`m4v`/`mj2`/`mov`/`mp4`,
    //   covering names the common table misses and agreeing with mp4/mov.
    Signature {
        names: &["cr3"],
        matches: Matcher::Test(|probe| {
            at(probe, 4, b"ftyp")
                && [8, 16, 20, 24]
                    .iter()
                    .any(|&offset| at(probe, offset, b"crx "))
        }),
    },
    Signature {
        names: &["3gp", "3g2", "3gpp", "ismv", "m4v", "mj2", "mov", "mp4"],
        matches: Matcher::Test(|probe| at(probe, 4, b"ftyp")),
    },
    // MPEG transport streams: sync byte 0x47 repeated 4 times at stride 188, 192 or 204, first
    // sync within one packet of probe start (`src/formats/video_formats.rs::has_mpegts_packets`).
    // XREF: same probe as the video-list gate for `.ts`/`.mts`, names the text list also claims
    // (`src/formats/video_formats.rs::list_matches_video` -> `looks_like_mpegts`, 2048-byte read).
    Signature {
        names: &["ts", "m2ts", "mts", "m2t", "tp", "tr", "tod"],
        matches: Matcher::Test(crate::formats::video_formats::has_mpegts_packets),
    },
    // MPEG program stream (`mpe`, `m2p`, DVD `vro`): pack header `00 00 01 BA` at 0.
    Signature {
        names: &["mpe", "m2p", "vro"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0x00, 0x00, 0x01, 0xBA])),
    },
    // MPEG elementary video stream (`m2v`, `m1v`, bare `mpg`): sequence header `00 00 01 B3` at 0.
    Signature {
        names: &["m2v", "m1v", "mpg"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0x00, 0x00, 0x01, 0xB3])),
    },
    // Raw H.264: start code then NAL type 7 (SPS) in the low 5 bits of the first body byte;
    // which profile it is, is the decoder's business.
    Signature {
        names: &["h264", "264", "h26l", "avc"],
        matches: Matcher::Test(is_h264_stream),
    },
    // Codecs beside H.264: each asks for the header a stream of that codec opens with rather
    // than the shared start code. One codec's names are listed together (`265`/`hevc`/`h265`).
    Signature {
        names: &["265", "hevc", "h265"],
        matches: Matcher::Test(is_hevc_stream),
    },
    Signature {
        names: &["266", "vvc", "h266"],
        matches: Matcher::Test(is_vvc_stream),
    },
    // AV1 OBU stream (not start-code framed): up to 3 chained length-prefixed units; an unsized
    // first unit must be temporal delimiter (2) or sequence header (1) and passes alone; sized
    // units need LEB128 sizes fitting the probe and >= 2 units chained.
    Signature {
        names: &["av1", "obu"],
        matches: Matcher::Test(is_av1_obu_stream),
    },
    // AVS/AVS+/AVS3 sequence header: start code `00 00 01 B0`, profile at 4, level at 5,
    // 14-bit width/height at bit offsets 49/63 in 16..=8192. WHY: the generations differ by
    // field offsets no file states, so one shape check covers `avs`, `avs2`, `avs3`, `cavs`.
    Signature {
        names: &["avs", "avs2", "avs3", "cavs"],
        matches: Matcher::Test(is_avs_sequence),
    },
    Signature {
        names: &["vc1"],
        matches: Matcher::Test(|probe| {
            at(probe, 0, &[0x00, 0x00, 0x01, 0x0F])
                && probe.get(4).is_some_and(|byte| byte & 0xC0 == 0xC0)
        }),
    },
    // Raw Dirac/VC-2: `BBCD` prefix, parse code at 4 in the format's 17-value set, BE
    // next-unit offset at 5 >= 13; if the next unit is inside the probe it must also start
    // `BBCD` and repeat that offset.
    Signature {
        names: &["drc", "vc2"],
        matches: Matcher::Test(is_dirac_stream),
    },
    Signature {
        names: &["apv"],
        matches: Matcher::Test(|probe| starts_with(probe, b"aPv1")),
    },
    Signature {
        names: &["evc"],
        matches: Matcher::Test(is_evc_stream),
    },
    // DV stream: DIF block header `1F 07 00 3F` at any offset in 0..1200. GOTCHA: `.dif` is
    // shared with a DIF spreadsheet; a DV stream matches this signature first (bytes and name
    // agree -> `Unknown`, `[ffmpeg]` claims `.dif` before `[libre]`), while a text `.dif` falls
    // to `probe.rs::GUARDS` (`matchers::spreadsheet_or_dv_stream`).
    Signature {
        names: &["dv", "dif"],
        matches: Matcher::Test(is_dv_stream),
    },
    Signature {
        names: &["ivf"],
        matches: Matcher::Test(|probe| starts_with(probe, b"DKIF")),
    },
    // MXF partition key `06 0E 2B 34`; `imx` is the Sony camera format that is MXF under
    // another name.
    Signature {
        names: &["mxf", "imx"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0x06, 0x0E, 0x2B, 0x34])),
    },
    Signature {
        names: &["nut"],
        matches: Matcher::Test(|probe| starts_with(probe, b"NUT/MULTI")),
    },
    Signature {
        names: &["y4m"],
        matches: Matcher::Test(|probe| starts_with(probe, b"YUV4MPEG2")),
    },
    // Bink: `BIK` at 0 (3 bytes, shared by Bink 1 and Bink 2 `bk2`).
    Signature {
        names: &["bik", "bk2"],
        matches: Matcher::Test(|probe| starts_with(probe, b"BIK")),
    },
    // Game/tool/camera containers with their own header or shape (exact bytes in `matchers.rs`
    // or inline): Id RoQ, Smacker (`SMK2`/`SMK4`), GameCube THP, XMV, TiVo YOP, GameCube RSD,
    // RealMedia (`rm`/`rmvb`), recorded RealMedia (`ivr`), FILM/CPK, GXF, IFV, KUX, Interplay
    // MVE, PMP, Scaleform USM, Dahua DAV, Vivo, VC-1 test stream (`rcv`), PlayStation STR,
    // Windows TV (`wtv`), Nullsoft NSV (`nsv`).
    Signature {
        names: &["roq"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0x84, 0x10, 0xFF, 0xFF, 0xFF, 0xFF])),
    },
    Signature {
        names: &["smk"],
        matches: Matcher::Test(|probe| starts_with(probe, b"SMK2") || starts_with(probe, b"SMK4")),
    },
    Signature {
        names: &["thp"],
        matches: Matcher::Test(|probe| starts_with(probe, b"THP\0")),
    },
    Signature {
        names: &["xmv"],
        matches: Matcher::Test(|probe| {
            at(probe, 12, b"xobX") && matches!(read_le32(probe, 16), Some(1..=4))
        }),
    },
    Signature {
        names: &["yop"],
        matches: Matcher::Test(is_yop),
    },
    Signature {
        names: &["rsd"],
        matches: Matcher::Test(is_rsd),
    },
    Signature {
        names: &["rm", "rmvb"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, b".RMF\x00\x00")
                || starts_with(probe, b".RMP\x00\x00")
                || starts_with(probe, &[0x2E, 0x72, 0x61, 0xFD])
        }),
    },
    // Recorded RealMedia (`ivr`, Real's recorder output, not the server): `.R1M\x00\x01\x01`
    // (7 bytes) or `.REC` (4 bytes).
    Signature {
        names: &["ivr"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, b".R1M\x00\x01\x01") || starts_with(probe, b".REC")
        }),
    },
    Signature {
        names: &["cpk"],
        matches: Matcher::Test(|probe| starts_with(probe, b"FILM") && at(probe, 16, b"FDSC")),
    },
    Signature {
        names: &["gxf"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, &[0x00, 0x00, 0x00, 0x00, 0x01, 0xBC])
                && at(probe, 10, &[0x00, 0x00, 0x00, 0x00, 0xE1, 0xE2])
        }),
    },
    Signature {
        names: &["ifv"],
        matches: Matcher::Test(|probe| {
            starts_with(
                probe,
                &[
                    0x11, 0xD2, 0xD3, 0xAB, 0xBA, 0xA9, 0xCF, 0x11, 0x8E, 0xE6, 0x00, 0xC0, 0x0C,
                    0x20, 0x53, 0x65, 0x44,
                ],
            )
        }),
    },
    Signature {
        names: &["kux"],
        matches: Matcher::Test(|probe| starts_with(probe, b"KDK\x00\x00")),
    },
    Signature {
        names: &["mve"],
        matches: Matcher::Test(|probe| contains(probe, b"Interplay MVE File\x1A\x00\x1A\x00")),
    },
    Signature {
        names: &["pmp"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, b"pmpm") && at(probe, 4, &[0x01, 0x00, 0x00, 0x00])
        }),
    },
    // Scaleform USM: `CRID` at 0 and `@UTF` at 32. FFmpeg has no demuxer for it; `file`'s table
    // names it.
    Signature {
        names: &["usm"],
        matches: Matcher::Test(|probe| starts_with(probe, b"CRID") && at(probe, 32, b"@UTF")),
    },
    Signature {
        names: &["dav"],
        matches: Matcher::Test(|probe| {
            starts_with(probe, b"DAHUA")
                || (starts_with(probe, b"DHAV")
                    && matches!(probe.get(4), Some(0xF0 | 0xF1 | 0xFC | 0xFD)))
        }),
    },
    Signature {
        names: &["viv"],
        matches: Matcher::Test(|probe| {
            probe.first() == Some(&0)
                && (at(probe, 4, b"Version:Vivo/") || at(probe, 5, b"Version:Vivo/"))
        }),
    },
    Signature {
        names: &["rcv"],
        matches: Matcher::Test(is_vc1_test_stream),
    },
    Signature {
        names: &["str"],
        matches: Matcher::Test(|probe| {
            starts_with(
                probe,
                &[
                    0x00, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0x00,
                ],
            )
        }),
    },
    Signature {
        names: &["wtv"],
        matches: Matcher::Test(|probe| {
            starts_with(
                probe,
                &[
                    0xB7, 0xD8, 0x00, 0x20, 0x37, 0x49, 0xDA, 0x11, 0xA6, 0x4E, 0x00, 0x07, 0xE9,
                    0x5E, 0xAD, 0x8D,
                ],
            )
        }),
    },
    Signature {
        names: &["nsv"],
        matches: Matcher::Test(|probe| starts_with(probe, b"NSVf") || starts_with(probe, b"NSVs")),
    },
    // Video formats recognized by shape rather than a fixed magic (exact checks in
    // `matchers.rs`): C93 block table (4 records, chained index/length), CDG (command byte
    // `0x09`/`0x00` at each 24-byte packet start, >= 8 packets, >= 3/4 graphics), CDXL header
    // fields, Moflex record table (`L2` magic + chaining (kind, size) pairs), H.261 and H.263
    // (picture start code seen twice). Content decides so a renamed non-video file is not shown
    // as one.
    Signature {
        names: &["c93"],
        matches: Matcher::Test(is_c93),
    },
    Signature {
        names: &["cdg"],
        matches: Matcher::Test(is_cdg),
    },
    Signature {
        names: &["cdxl", "xl"],
        matches: Matcher::Test(is_cdxl),
    },
    Signature {
        names: &["moflex"],
        matches: Matcher::Test(is_moflex),
    },
    Signature {
        names: &["h261"],
        matches: Matcher::Test(is_h261_picture),
    },
    Signature {
        names: &["h263"],
        matches: Matcher::Test(is_h263_picture),
    },
    // ------------------------------------------------------------------ audio / text / fonts
    // Ogg carrying Theora (`OggS` at 0 and `theora` anywhere in the probe) -> video. ORDER:
    // this entry MUST precede the sound Ogg entry below: a Theora film with Vorbis audio
    // contains both strings, and `probe.rs::detected_names` takes the first matching entry.
    Signature {
        names: &["ogv", "ogm"],
        matches: Matcher::Test(|probe| starts_with(probe, b"OggS") && contains(probe, b"theora")),
    },
    // Ogg sound: `OggS` at 0 and any of `vorbis`, `OpusHead`, `Speex`, `fLaC` anywhere in the
    // probe (`matchers::is_ogg_sound`). Does NOT check for Theora's absence — ORDER against the
    // `ogv`/`ogm` entry above is what makes a Theora+Vorbis film video.
    Signature {
        names: &["ogg", "oga", "opus", "spx"],
        matches: Matcher::Test(is_ogg_sound),
    },
    // Audio formats the common table has no signature for: magic at the file front. A file of
    // one of these names with no matching bytes falls back to its name (`[audio]` list).
    //
    // Musepack: `MPCK` (SV8) or `MP+` (older).
    Signature {
        names: &["mpc"],
        matches: Matcher::Test(|probe| starts_with(probe, b"MPCK") || starts_with(probe, b"MP+")),
    },
    // WavPack: `wvpk` at 0.
    Signature {
        names: &["wv"],
        matches: Matcher::Test(|probe| starts_with(probe, b"wvpk")),
    },
    // True Audio: `TTA1` at 0.
    Signature {
        names: &["tta"],
        matches: Matcher::Test(|probe| starts_with(probe, b"TTA1")),
    },
    // TAK: magic `tBaK` at 0 (name reversed, case flipped).
    Signature {
        names: &["tak"],
        matches: Matcher::Test(|probe| starts_with(probe, b"tBaK")),
    },
    // OptimFROG: `OFR ` (stream only) or `OFS ` (samples in a separate file) at 0.
    Signature {
        names: &["ofr", "ofs"],
        matches: Matcher::Test(|probe| starts_with(probe, b"OFR ") || starts_with(probe, b"OFS ")),
    },
    // Shorten: magic `ajkg` at 0.
    Signature {
        names: &["shn"],
        matches: Matcher::Test(|probe| starts_with(probe, b"ajkg")),
    },
    // Philips DSD (DFF): IFF form `FRM8` at 0.
    Signature {
        names: &["dff"],
        matches: Matcher::Test(|probe| starts_with(probe, b"FRM8")),
    },
    // Unix audio containers: AU/SND `.snd` at 0, Apple CAF `caff` at 0.
    Signature {
        names: &["au", "snd"],
        matches: Matcher::Test(|probe| starts_with(probe, b".snd")),
    },
    Signature {
        names: &["caf"],
        matches: Matcher::Test(|probe| starts_with(probe, b"caff")),
    },
    // Creative Voice: starts with `Creative Voice File`.
    Signature {
        names: &["voc"],
        matches: Matcher::Test(|probe| starts_with(probe, b"Creative Voice File")),
    },
    // Cinema codecs by sync word: Dolby AC-3/E-AC-3 `0B 77` at 0; DTS `7F FE 80 01` at 0.
    Signature {
        names: &["ac3", "eac3"],
        matches: Matcher::Test(|probe| starts_with(probe, &[0x0B, 0x77])),
    },
    Signature {
        names: &["dts", "dtshd"],
        matches: Matcher::Test(|probe| at(probe, 0, &[0x7F, 0xFE, 0x80, 0x01])),
    },
    // RealAudio: `.ra\xfd` at 0.
    Signature {
        names: &["ra"],
        matches: Matcher::Test(|probe| starts_with(probe, b".ra\xfd")),
    },
    // PostScript (`eps`, `epsi`, `ai`, `ps`): `%!PS-Adobe` at 0. PDF needs no entry: the common
    // table names it.
    Signature {
        names: &["eps", "epsi", "ai", "ps"],
        matches: Matcher::Test(|probe| starts_with(probe, b"%!PS-Adobe")),
    },
    // RTF (`{\rtf` at 0): a document-named RTF is shown as text, which the text lists would
    // have done anyway.
    Signature {
        names: &["rtf"],
        matches: Matcher::Test(|probe| starts_with(probe, b"{\\rtf")),
    },
    // TrueType collection (`ttcf` at 0): the one font container the common `infer` table
    // lacks, because it holds faces rather than a face.
    Signature {
        names: &["ttc"],
        matches: Matcher::Test(|probe| starts_with(probe, b"ttcf")),
    },
];
