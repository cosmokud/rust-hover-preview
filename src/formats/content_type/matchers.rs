//! Byte-probe predicates pointed at by `src/formats/content_type/signatures.rs::SIGNATURES`
//! and `src/formats/content_type/probe.rs::GUARDS`, plus the bounded byte/bit readers they
//! are built from.
//!
//! Nothing here touches disk or `CONFIG`: every predicate inspects the probe slice (at most
//! `crate::formats::head::PROBE_BYTES` = 4096 bytes) and answers `bool`, `Content`, `Option`
//! or a sub-slice. All offsets are byte indices from the probe start unless tagged `UNIT`.

use super::probe::Content;
use crate::config::config::PreviewType;

// ---- format probes called from src/formats/content_type/signatures.rs::SIGNATURES and
// ---- src/formats/content_type/probe.rs::GUARDS

/// ARJ archive: magic `60 EA` at 0 and little-endian header length at 2 in `10..=4096`
/// (rejects files that merely start with the two magic bytes).
pub(super) fn is_arj_archive(probe: &[u8]) -> bool {
    starts_with(probe, &[0x60, 0xEA])
        && read_le16(probe, 2).is_some_and(|header| (10..=4_096).contains(&header))
}

/// cpio archive: ASCII magic `070701` (newc), `070702` (crc) or `070707` (odc) at 0, or
/// the old binary magic `0xC771` at 0 in either byte order (`C7 71` or `71 C7`).
pub(super) fn is_cpio_archive(probe: &[u8]) -> bool {
    starts_with(probe, b"070701")
        || starts_with(probe, b"070702")
        || starts_with(probe, b"070707")
        || starts_with(probe, &[0xC7, 0x71])
        || starts_with(probe, &[0x71, 0xC7])
}

/// LHA archive: `-lh` at bytes 2..5 (bytes 0..2 are header size + checksum) and an ASCII
/// level digit at byte 5 (e.g. `-lh5-`).
pub(super) fn is_lha_archive(probe: &[u8]) -> bool {
    at(probe, 2, b"-lh") && probe.get(5).is_some_and(|level| level.is_ascii_digit())
}

/// SquashFS image: magic `hsqs`, `sqsh`, `shsq` or `qshs` at 0 (the four byte orders).
pub(super) fn is_squashfs(probe: &[u8]) -> bool {
    ["hsqs", "sqsh", "shsq", "qshs"]
        .iter()
        .any(|magic| starts_with(probe, magic.as_bytes()))
}

/// Macintosh HFS/HFSX volume: `BD` at 1024 and `H+` (HFS) or `HX` (HFSX) at 1026.
pub(super) fn is_hfs_volume(probe: &[u8]) -> bool {
    at(probe, 1024, &[0x42, 0x44]) && (at(probe, 1026, b"H+") || at(probe, 1026, b"HX"))
}

/// Package declaring its MIME type in a zip: the first local file header is a stored
/// `mimetype` entry whose 8-character name sits at 30 and whose content sits at 38.
///
/// INVARIANT: compression method 0 at 8..10, filename length 8 and extra length 0 at 26..30,
/// `mimetype` at 30..38, `mime` at 38, and the next local header's leading `P`
/// (`PK\x03\x04`) at `38 + mime.len()`. The trailing `P` stops a prefix subtype (e.g.
/// `...graphics-template`) from matching the shorter type (`...graphics`).
pub(super) fn is_declared_package(probe: &[u8], mime: &[u8]) -> bool {
    at(probe, 0, b"PK\x03\x04")
        // Compression method 0 (stored): makes the fixed offsets 30/38 valid.
        && at(probe, 8, &[0x00, 0x00])
        && at(probe, 26, &[0x08, 0x00, 0x00, 0x00])
        && at(probe, 30, b"mimetype")
        && at(probe, 38, mime)
        && probe.get(38 + mime.len()) == Some(&b'P')
}

/// DirectDraw Surface: `DDS ` at 0 and little-endian header size 124 (`0x7C`) at 4.
pub(super) fn is_dds_surface(probe: &[u8]) -> bool {
    starts_with(probe, b"DDS ") && at(probe, 4, &[0x7C, 0x00, 0x00, 0x00])
}

/// OpenEXR picture: magic `76 2F 31 01` at 0 (little-endian 20000630, the format version).
pub(super) fn is_openexr(probe: &[u8]) -> bool {
    starts_with(probe, &[0x76, 0x2F, 0x31, 0x01])
}

/// Radiance HDR picture: `#?RADIANCE` or the legacy `#?RGBE` spelling at 0.
pub(super) fn is_radiance_picture(probe: &[u8]) -> bool {
    starts_with(probe, b"#?RADIANCE") || starts_with(probe, b"#?RGBE")
}

/// Netpbm picture: `P1`..`P6` + ASCII whitespace + a digit at 0..3 (first digit of the
/// size follows), or PAM `P7\n` whose first 256 bytes contain `WIDTH`, `HEIGHT` and `ENDHDR`.
pub(super) fn is_netpbm(probe: &[u8]) -> bool {
    match probe.get(0..3) {
        Some([b'P', b'1'..=b'6', separator]) if separator.is_ascii_whitespace() => {
            probe.get(3).is_some_and(|byte| byte.is_ascii_digit())
        }
        Some([b'P', b'7', b'\n']) => {
            let header = &probe[..probe.len().min(256)];

            contains(header, b"WIDTH") && contains(header, b"HEIGHT") && contains(header, b"ENDHDR")
        }
        _ => false,
    }
}

/// Kodak Photo CD: `PCD_IPI` at 2048 (padded image pac header) or `PCD_OPA` at 0 (overview pac).
pub(super) fn is_photo_cd(probe: &[u8]) -> bool {
    at(probe, 2048, b"PCD_IPI") || starts_with(probe, b"PCD_OPA")
}

/// ZSoft PCX picture: manufacturer `0x0A` at 0, version at 1 in {0,2,3,4,5}, encoding
/// at 2 in {0,1}, bits-per-pixel at 3 > 0, and the image window bytes 8..12 (xmax/ymax)
/// not all zero.
pub(super) fn is_pcx(probe: &[u8]) -> bool {
    matches!(probe.first(), Some(0x0A))
        && matches!(probe.get(1), Some(0x00 | 0x02 | 0x03 | 0x04 | 0x05))
        && matches!(probe.get(2), Some(0x00 | 0x01))
        && probe.get(3).is_some_and(|bits| *bits > 0)
        && probe
            .get(8..12)
            .is_some_and(|palette| palette != [0x00, 0x00, 0x00, 0x00])
}

/// QuickDraw PICT: version opcode at 522 - `00 11 02 FF` (v2) or `11 01` (v1).
pub(super) fn is_quickdraw_pict(probe: &[u8]) -> bool {
    at(probe, 522, &[0x00, 0x11, 0x02, 0xFF]) || at(probe, 522, &[0x11, 0x01])
}

/// JPEG 2000: JP2 signature box content at 4..12 (`jP  ` + `0D 0A 87 0A`; the 12-byte
/// box starts at 0 with its 4-byte length), or raw codestream marker `FF 4F FF 51` at 0.
pub(super) fn is_jpeg2000(probe: &[u8]) -> bool {
    at(probe, 4, &[b'j', b'P', b' ', b' ', 0x0D, 0x0A, 0x87, 0x0A])
        || starts_with(probe, &[0xFF, 0x4F, 0xFF, 0x51])
}

/// FITS picture: 80-byte ASCII cards; probe starts with `SIMPLE  =` and contains `BITPIX`
/// anywhere in the probe.
pub(super) fn is_fits(probe: &[u8]) -> bool {
    starts_with(probe, b"SIMPLE  =") && contains(probe, b"BITPIX")
}

/// Silicon Graphics image: magic `01 DA` (big-endian) or `DA 01` (little-endian) at 0;
/// storage byte 2 in {0,1}; bytes-per-channel byte 3 in {1,2}.
pub(super) fn is_silicon_graphics(probe: &[u8]) -> bool {
    let magic = probe.get(0..2);

    if !matches!(magic, Some([0x01, 0xDA]) | Some([0xDA, 0x01])) {
        return false;
    }

    matches!(probe.get(2), Some(0x00 | 0x01)) && matches!(probe.get(3), Some(0x01 | 0x02))
}

/// Olympus/Panasonic raw TIFF variants: TIFF byte order (`II`/`MM`) followed by a vendor
/// magic at 0..4 instead of the TIFF version: `IIRO`, `MMOR`, `IIRS` (Olympus ORF) or
/// `IIU\0` (Panasonic RW2). A plain TIFF (`II*\0`/`MM\0*`) does not match; its name decides.
pub(super) fn is_raw_tiff_variant(probe: &[u8]) -> bool {
    matches!(
        probe.get(0..4),
        Some([0x49, 0x49, 0x52, 0x4F])
            | Some([0x4D, 0x4D, 0x4F, 0x52])
            | Some([0x49, 0x49, 0x52, 0x53])
            | Some([0x49, 0x49, 0x55, 0x00])
    )
}

/// Whether `names` (from `infer`) names the TIFF container rather than a distinct picture
/// format: true iff any name is `tif`/`tiff` (ASCII case-insensitive).
///
/// WHY: camera raws (`.nef`, `.cr2`, `.arw`, `.dng`, `.pef`, ...) are TIFFs, so `infer`
/// reports `tif`/`tiff`. `src/formats/content_type/probe.rs::classify` asks this so a name
/// the `[magick]` list claims answers `PreviewType::Magick`; otherwise it falls through to
/// `kind_claiming(names, config)` (`[image]` claims `tif`). A `.tif`/`.tiff` file agrees with
/// the names earlier in `classify` and returns `Content::Unknown` before this check.
pub(super) fn names_the_container_of_a_raw(names: &[&str]) -> bool {
    names
        .iter()
        .any(|name| name.eq_ignore_ascii_case("tif") || name.eq_ignore_ascii_case("tiff"))
}

/// Corel RIFF form (`CDR`, `CMX`): `RIFF` or `RIFX` at 0, and the first 3 bytes of the
/// 4-byte form type at 8..11 equal `form` case-insensitively.
pub(super) fn is_riff_form(probe: &[u8], form: &[u8]) -> bool {
    if !starts_with(probe, b"RIFF") && !starts_with(probe, b"RIFX") {
        return false;
    }

    let Some(kind) = probe.get(8..11) else {
        return false;
    };

    kind.eq_ignore_ascii_case(form)
}

/// Enhanced metafile: EMR_HEADER record type 1 at 0..4, ` EMF` at 40..44, version
/// `00 00 01 00` at 44..48, and little-endian header size at 4 >= 88.
pub(super) fn is_enhanced_metafile(probe: &[u8]) -> bool {
    starts_with(probe, &[0x01, 0x00, 0x00, 0x00])
        && at(probe, 40, b" EMF")
        && at(probe, 44, &[0x00, 0x00, 0x01, 0x00])
        && matches!(read_le32(probe, 4), Some(size) if size >= 88)
}

/// Windows metafile: placeable header key `D7 CD C6 9A` at 0, or a bare metafile with
/// mtType 1|2 at byte 0 and header-size word 9 (`09 00`) at 2..4 (both versions).
pub(super) fn is_windows_metafile(probe: &[u8]) -> bool {
    if starts_with(probe, &[0xD7, 0xCD, 0xC6, 0x9A]) {
        return true;
    }

    matches!(probe.first(), Some(0x01 | 0x02)) && at(probe, 2, &[0x09, 0x00])
}

/// Computer Graphics Metafile: clear-text `BEGMF` at 0, or binary first element big-endian
/// at 0 with top 11 bits `0x0020` (class 0, id `0x20` = BEGIN METAFILE; low 5 bits are the
/// parameter length and are masked out).
pub(super) fn is_cgm(probe: &[u8]) -> bool {
    if starts_with(probe, b"BEGMF") {
        return true;
    }

    read_be16(probe, 0).is_some_and(|element| element & 0xFFE0 == 0x0020)
}

/// ClarisWorks document: version byte at 0 in 1..=6 and `BOBO` or `CWKJ` at 4..8.
pub(super) fn is_clarisworks(probe: &[u8]) -> bool {
    probe
        .first()
        .is_some_and(|version| (1..=6).contains(version))
        && (at(probe, 4, b"BOBO") || at(probe, 4, b"CWKJ"))
}

/// dBASE table (no magic): version byte at 0 in the 17 registered values, month at 2 in
/// 1..=12, day at 3 in 1..=31 (year byte 1 is not checked), little-endian header length at
/// 8 >= `0x21`, and header byte 27 == 0 (not the `0x0D` field-descriptor terminator at
/// `header_length - 1`).
pub(super) fn is_dbase_table(probe: &[u8]) -> bool {
    const VERSIONS: [u8; 17] = [
        0x02, 0x03, 0x04, 0x05, 0x30, 0x31, 0x32, 0x43, 0x62, 0x7B, 0x83, 0x87, 0x8B, 0x8E, 0xCB,
        0xE5, 0xF4,
    ];

    let (Some(version), Some(month), Some(day)) = (probe.first(), probe.get(2), probe.get(3))
    else {
        return false;
    };

    VERSIONS.contains(version)
        && (1..=12).contains(month)
        && (1..=31).contains(day)
        && matches!(read_le16(probe, 8), Some(length) if length >= 0x21)
        && probe.get(27) == Some(&0x00)
}

/// DXF drawing: binary sentinel `AutoCAD Binary DXF` at 0, or ASCII DXF delegated to
/// `crate::formats::model_formats::ascii_dxf` (optional UTF-8 BOM, up to 4 spaces/tabs, then
/// `0\r\nSECTION` or `0\nSECTION`).
///
/// XREF: `src/formats/model_formats.rs::MODEL_FORMATS` uses the same `ascii_dxf` for the
/// `dxf` name; `src/formats/routing.rs::claim_libre` and `src/formats/routing.rs::claim_models`
/// settle the 3D-model vs 2D-sheet split through
/// `src/formats/model_formats.rs::claims_content`.
pub(super) fn is_dxf(probe: &[u8]) -> bool {
    starts_with(probe, b"AutoCAD Binary DXF")
        || crate::formats::model_formats::ascii_dxf(probe, probe.len() as u64)
}

/// PageMaker: tag `FF 99` or `99 FF` at 6 and the 2-byte version at 110 (`00 06` = `pm6`,
/// `32 06` = `pmd`; see `src/formats/content_type/signatures.rs`).
pub(super) fn is_pagemaker(probe: &[u8], version: &[u8]) -> bool {
    (at(probe, 6, &[0xFF, 0x99]) || at(probe, 6, &[0x99, 0xFF])) && at(probe, 110, version)
}

/// WordPerfect container: magic `FF 57 50 43` (`\xFFWPC`) at 0, product byte `0x01` at 8,
/// and file-type byte at 9 equal to `file_type` (`10` = `wpd` document, `22` = `wpg`
/// drawing; see `src/formats/content_type/signatures.rs`).
pub(super) fn is_wordperfect(probe: &[u8], file_type: u8) -> bool {
    starts_with(probe, &[0xFF, 0x57, 0x50, 0x43])
        && probe.get(8) == Some(&0x01)
        && probe.get(9) == Some(&file_type)
}

/// H.265/HEVC stream: `nal_body` (start code), then a 2-byte NAL header with forbidden bit
/// 7 clear, temporal-id-plus-1 (second & 0x07) non-zero, 6-bit layer id <= 62, and type
/// `(first >> 1) & 0x3F` equal to 32 (VPS, also requiring reserved `FF FF` at body + 4),
/// 33..=35 (SPS/PPS/AUD), 39/40 (SEI) or 16..=23 (IRAP coded pictures).
pub(super) fn is_hevc_stream(probe: &[u8]) -> bool {
    let Some(body) = nal_body(probe) else {
        return false;
    };

    let (Some(&first), Some(&second)) = (body.first(), body.get(1)) else {
        return false;
    };

    let kind = (first >> 1) & 0x3F;
    let layer = ((first & 0x01) << 5) | (second >> 3);

    if first & 0x80 != 0 || second & 0x07 == 0 || layer > 62 {
        return false;
    }

    match kind {
        // VPS (type 32): reserved 16 bits must be ones at body[4..6].
        32 => at(body, 4, &[0xFF, 0xFF]),
        33..=35 | 39 | 40 | 16..=23 => true,
        _ => false,
    }
}

/// H.266/VVC stream: `nal_body` (start code), then a 2-byte NAL header: top two bits of
/// the first byte zero (forbidden + reserved), low three bits of the second byte
/// (temporal-id-plus-1) non-zero. GOTCHA: `(second >> 3) <= 31` is always true for a `u8`,
/// so every VVC NAL unit type passes; this is a shape check only.
pub(super) fn is_vvc_stream(probe: &[u8]) -> bool {
    let Some(body) = nal_body(probe) else {
        return false;
    };

    let (Some(&first), Some(&second)) = (body.first(), body.get(1)) else {
        return false;
    };

    first & 0xC0 == 0 && second & 0x07 != 0 && (second >> 3) <= 31
}

/// AV1 OBU stream: up to 3 OBUs chained from offset 0. Each header byte must have bit 7
/// (forbidden) and bit 0 (reserved) clear and type `(header >> 3) & 0x0F` in `1..=8 | 15`;
/// extension bit 2 skips one byte; has_size bit 1 gates a LEB128 size (up to 5 bytes,
/// shift > 28 rejected); each unit's `end = index + size` must be <= `probe.len()`.
///
/// GOTCHA: an unsized first OBU of type 1 (sequence header) or 2 (temporal delimiter)
/// returns true immediately, even alone. Sized OBUs must chain and at least 2 units must
/// be followed (`units >= 2`), so one sized OBU ending at `probe.len()` returns false; after
/// 3 units the check stops and trailing bytes are ignored.
pub(super) fn is_av1_obu_stream(probe: &[u8]) -> bool {
    let mut offset = 0;
    let mut units = 0;

    while units < 3 {
        let Some(&header) = probe.get(offset) else {
            return false;
        };

        if header & 0x81 != 0 {
            return false;
        }

        let kind = (header >> 3) & 0x0F;
        let extension = (header >> 2) & 0x01 != 0;
        let sized = (header >> 1) & 0x01 != 0;

        if !matches!(kind, 1..=8 | 15) {
            return false;
        }

        if !sized {
            // Unsized OBU runs to stream end: only an initial type 1 (sequence header) or
            // 2 (temporal delimiter) is accepted, and it returns true on its own.
            return units == 0 && matches!(kind, 1 | 2);
        }

        let mut size = 0usize;
        let mut shift = 0;
        let mut index = offset + 1 + usize::from(extension);

        loop {
            let Some(&byte) = probe.get(index) else {
                return false;
            };

            size |= usize::from(byte & 0x7F) << shift;
            index += 1;

            if byte & 0x80 == 0 {
                break;
            }

            shift += 7;
            if shift > 28 {
                return false;
            }
        }

        // The unit's declared bytes must fit inside the probe; an incomplete chain is rejected.
        let end = index + size;

        if end > probe.len() {
            return false;
        }

        offset = end;
        units += 1;

        if offset == probe.len() {
            break;
        }
    }

    units >= 2
}

/// AVS/AVS+/AVS3 sequence header: start code `00 00 01 B0` at 0, profile at 4 in
/// {0x10,0x12,0x20,0x22,0x42,0x48,0x50,0x62,0x66,0x74,0x80,0x82}, level at 5 in 1..=0x88,
/// and 14-bit width/height at UNIT bit offsets 49 and 63 each in 16..=8192 (MSB-first from
/// probe start).
///
/// WHY: the AVS generations share this start code and profile range and differ in bit
/// offsets a decoder would need; the profile set excludes the MPEG-4 visual object sequence
/// profiles that share `00 00 01 B0`.
pub(super) fn is_avs_sequence(probe: &[u8]) -> bool {
    if !at(probe, 0, &[0x00, 0x00, 0x01, 0xB0]) {
        return false;
    }

    let (Some(&profile), Some(&level)) = (probe.get(4), probe.get(5)) else {
        return false;
    };

    if !matches!(
        profile,
        0x10 | 0x12 | 0x20 | 0x22 | 0x42 | 0x48 | 0x50 | 0x62 | 0x66 | 0x74 | 0x80 | 0x82
    ) || level == 0
        || level > 0x88
    {
        return false;
    }

    // 4-byte start code + profile + level + 1 progressive flag = 49 bits; width is 14 bits,
    // height the next 14.
    const SIZES_AT: usize = 4 * 8 + 17;

    let (Some(width), Some(height)) = (
        read_bits(probe, SIZES_AT, 14),
        read_bits(probe, SIZES_AT + 14, 14),
    ) else {
        return false;
    };

    (16..=8192).contains(&width) && (16..=8192).contains(&height)
}

/// Raw Dirac/VC-2 stream: `BBCD` at 0, parse-code byte at 4 in a 17-value set, and
/// big-endian `next` at 5 >= 13. If `probe[next..]` holds at least 13 bytes, that second
/// unit must also start `BBCD` and its big-endian field at `rest[9..13]` must equal `next`;
/// otherwise the prefix + parse code suffice.
pub(super) fn is_dirac_stream(probe: &[u8]) -> bool {
    const PARSE_CODES: [u8; 17] = [
        0x00, 0x10, 0x20, 0x30, 0x08, 0x48, 0xC8, 0xE8, 0x0A, 0x0C, 0x0D, 0x0E, 0x4C, 0x09, 0xCC,
        0x88, 0xCB,
    ];

    if !starts_with(probe, b"BBCD") {
        return false;
    }

    let Some(&parse_code) = probe.get(4) else {
        return false;
    };

    if !PARSE_CODES.contains(&parse_code) {
        return false;
    }

    let Some(next) = read_be32(probe, 5) else {
        return false;
    };

    if next < 13 {
        return false;
    }

    // If the next unit lies in the probe, both units must agree on `next`; if it lies
    // beyond the probe, the prefix and parse code already answered.
    match probe.get(next as usize..) {
        Some(rest) if rest.len() >= 13 => at(rest, 0, b"BBCD") && read_be32(rest, 9) == Some(next),
        _ => true,
    }
}

/// EVC stream: up to 3 length-prefixed units, each with a big-endian length at `offset`
/// (>= 2), a header byte at `offset + 4` with bit 7 clear and type `(header >> 1) & 0x3F`
/// in 1..=62, and `offset + 4 + length <= probe.len()`.
pub(super) fn is_evc_stream(probe: &[u8]) -> bool {
    let mut offset = 0;

    for _ in 0..3 {
        let Some(length) = read_be32(probe, offset) else {
            return false;
        };

        if length < 2 {
            return false;
        }

        let start = offset + 4;
        let end = start + length as usize;

        let (Some(&header), true) = (probe.get(start), end <= probe.len()) else {
            return false;
        };

        let kind = (header >> 1) & 0x3F;

        if header & 0x80 != 0 || kind == 0 || kind == 63 {
            return false;
        }

        offset = end;
    }

    true
}

/// DV stream: DIF block header `1F 07 00 3F` at any offset in `0..1200` (`take(1200)`
/// offsets, not 1 KiB).
pub(super) fn is_dv_stream(probe: &[u8]) -> bool {
    (0..probe.len().saturating_sub(3))
        .take(1200)
        .any(|offset| at(probe, offset, &[0x1F, 0x07, 0x00, 0x3F]))
}

/// VC-1 test stream: byte 3 == `0xC5`, little-endian size at 4, and `0C 00 00 00` at
/// `size + 16`.
pub(super) fn is_vc1_test_stream(probe: &[u8]) -> bool {
    if probe.get(3) != Some(&0xC5) {
        return false;
    }

    let Some(size) = read_le32(probe, 4) else {
        return false;
    };

    at(probe, size as usize + 16, &[0x0C, 0x00, 0x00, 0x00])
}

/// TiVo YOP stream: `YO` at 0..2, bytes 2..4 < 10, bytes 6 and 7 non-zero, bytes 8 and
/// 10 even, little-endian size at 18 >= 920.
pub(super) fn is_yop(probe: &[u8]) -> bool {
    let (Some(&first), Some(&second), Some(&third), Some(&fourth)) =
        (probe.first(), probe.get(1), probe.get(2), probe.get(3))
    else {
        return false;
    };

    if first != b'Y' || second != b'O' || third >= 10 || fourth >= 10 {
        return false;
    }

    probe.get(6) != Some(&0)
        && probe.get(7) != Some(&0)
        && probe.get(8).is_some_and(|byte| byte & 1 == 0)
        && probe.get(10).is_some_and(|byte| byte & 1 == 0)
        && read_le16(probe, 18).is_some_and(|size| size >= 920)
}

/// GameCube RSD stream: `RSD` at 0, version byte at 3 in `'2'..='6'`, little-endian
/// count at 8 in 1..=256, little-endian rate at 16 in 1..=384_000.
pub(super) fn is_rsd(probe: &[u8]) -> bool {
    if !starts_with(probe, b"RSD") {
        return false;
    }

    matches!(probe.get(3), Some(b'2'..=b'6'))
        && read_le32(probe, 8).is_some_and(|count| (1..=256).contains(&count))
        && read_le32(probe, 16).is_some_and(|rate| (1..=384_000).contains(&rate))
}

/// Interplay C93 movie: four 4-byte block records at 0..16; each has a little-endian
/// number at +0 matching the running index (starts 1, `wrapping_add(length)` after each),
/// a non-zero length byte at +2 and a non-zero frames byte at +3.
pub(super) fn is_c93(probe: &[u8]) -> bool {
    let mut index = 1;

    for record in 0..4 {
        let offset = record * 4;

        let (Some(number), Some(length), Some(frames)) = (
            read_le16(probe, offset),
            probe.get(offset + 2),
            probe.get(offset + 3),
        ) else {
            return false;
        };

        if number != index || *length == 0 || *frames == 0 {
            return false;
        }

        index = index.wrapping_add(u16::from(*length));
    }

    true
}

/// CD Graphics (CD+G) stream: 24-byte packets, at least 8 and at most 64 examined; each
/// packet's command byte `(b & 0x3F)` must be `0x09` (graphics) or `0x00` (undefined), and
/// graphics packets must be >= 3/4 of examined (`commands * 4 >= packets * 3`).
pub(super) fn is_cdg(probe: &[u8]) -> bool {
    const PACKET: usize = 24;
    const EXAMINED: usize = 64;

    let packets = (probe.len() / PACKET).min(EXAMINED);

    if packets < 8 {
        return false;
    }

    let mut commands = 0;

    for packet in 0..packets {
        let Some(byte) = probe.get(packet * PACKET) else {
            return false;
        };

        match byte & 0x3F {
            0x09 => commands += 1,
            0x00 => {}
            _ => return false,
        }
    }

    commands * 4 >= packets * 3
}

/// Commodore CDXL stream (header fields only; no magic): >= 32 bytes; kind byte 0 <= 1;
/// flags byte 1; little-endian size at 2; big-endian width/height at 14/16 in 1..=640 /
/// 1..=480; byte 18 == 0; planes byte 19 in {6,8,24}; big-endian palette/audio/rate at
/// 20/22/24 (palette 1..=768 for kind 0, 1..=512 for kind 1; audio 0 => rate 0; kind 0
/// also requires byte 26 != 0 and rate != 0); bytes 29..32 zero; size > palette +
/// audio * (1 or 2 channels; bit `flags & 0x10`) + 32.
pub(super) fn is_cdxl(probe: &[u8]) -> bool {
    if probe.len() < 32 {
        return false;
    }

    let (Some(&kind), Some(&planes), Some(&reserved)) =
        (probe.first(), probe.get(19), probe.get(18))
    else {
        return false;
    };

    if kind > 1 || !matches!(planes, 6 | 8 | 24) || reserved != 0 || !at(probe, 29, &[0, 0, 0]) {
        return false;
    }

    let (Some(palette), Some(audio), Some(rate)) = (
        read_be16(probe, 20),
        read_be16(probe, 22),
        read_be16(probe, 24),
    ) else {
        return false;
    };

    if palette == 0
        || (kind == 1 && palette > 512)
        || (kind == 0 && palette > 768)
        || (audio == 0 && rate != 0)
        || (kind == 0 && (probe.get(26) == Some(&0) || rate == 0))
    {
        return false;
    }

    let (Some(width), Some(height)) = (read_be16(probe, 14), read_be16(probe, 16)) else {
        return false;
    };

    if width == 0 || width > 640 || height == 0 || height > 480 {
        return false;
    }

    let (Some(size), Some(&flags)) = (read_be32(probe, 2), probe.get(1)) else {
        return false;
    };

    let channels = 1 + u32::from(flags & 0x10 != 0);

    size > u32::from(palette) + u32::from(audio) * channels + 32
}

/// Moflex movie: big-endian magic `0x4C32` (`L2`) at 0, big-endian field at 12 non-zero;
/// record table from 14: pairs of big-endian (kind, size), stepping `offset += 4 + size`
/// until (0,0) returns true. Kind != 0 with size == 0, or a table running past the probe,
/// returns false.
pub(super) fn is_moflex(probe: &[u8]) -> bool {
    if read_be16(probe, 0) != Some(0x4C32) {
        return false;
    }

    if read_be16(probe, 12).is_none_or(|field| field == 0) {
        return false;
    }

    let mut offset = 14;

    while let (Some(kind), Some(size)) = (read_be16(probe, offset), read_be16(probe, offset + 2)) {
        if kind == 0 && size == 0 {
            return true;
        }

        if size == 0 {
            return false;
        }

        offset += 4 + usize::from(size);
    }

    false
}

/// H.261 picture: 20-bit picture start code (`00 01` + high nibble 0; low nibble unchecked)
/// at 0, and the same code again at an offset in `3..probe.len() - 2` (one start code per
/// picture).
pub(super) fn is_h261_picture(probe: &[u8]) -> bool {
    let start = |probe: &[u8], offset: usize| {
        at(probe, offset, &[0x00, 0x01])
            && probe.get(offset + 2).is_some_and(|byte| byte & 0xF0 == 0)
    };

    if !start(probe, 0) {
        return false;
    }

    (3..probe.len().saturating_sub(2)).any(|offset| start(probe, offset))
}

/// H.263 picture: 22-bit picture start code (`00 00` + byte & 0xFC == 0x80) at 0, and the
/// same code again at an offset in `3..probe.len() - 2`.
pub(super) fn is_h263_picture(probe: &[u8]) -> bool {
    let start = |probe: &[u8], offset: usize| {
        at(probe, offset, &[0x00, 0x00])
            && probe
                .get(offset + 2)
                .is_some_and(|byte| byte & 0xFC == 0x80)
    };

    if !start(probe, 0) {
        return false;
    }

    (3..probe.len().saturating_sub(2)).any(|offset| start(probe, offset))
}

/// Bytes after a leading Annex-B start code: the first non-zero byte must be at index >= 2
/// and equal `0x01` (`00 00 01`, extra leading zeros allowed); returns `probe[start+1..]`,
/// None when the probe does not open with a start code.
pub(super) fn nal_body(probe: &[u8]) -> Option<&[u8]> {
    let start = probe.iter().position(|byte| *byte != 0)?;

    if start < 2 || probe.get(start) != Some(&1) {
        return None;
    }

    probe.get(start + 1..)
}

/// H.264 elementary stream: leading start code (`nal_body`) then NAL unit type 7
/// (sequence parameter set) in the low 5 bits of the first body byte.
pub(super) fn is_h264_stream(probe: &[u8]) -> bool {
    nal_body(probe).is_some_and(|body| body.first().is_some_and(|header| header & 0x1F == 7))
}

/// UNIT: `count` bits read MSB-first starting at bit index `start` from probe start (bit 0
/// is the high bit of `probe[0]`); None when `start + count` exceeds `probe.len() * 8`.
pub(super) fn read_bits(probe: &[u8], start: usize, count: usize) -> Option<u32> {
    if start + count > probe.len() * 8 {
        return None;
    }

    let mut value = 0;

    for bit in start..start + count {
        let byte = probe[bit / 8];
        value = (value << 1) | u32::from((byte >> (7 - bit % 8)) & 1);
    }

    Some(value)
}

/// UNIT: big-endian `u16` at byte `offset`; None if the probe is too short.
pub(super) fn read_be16(probe: &[u8], offset: usize) -> Option<u16> {
    Some(u16::from_be_bytes(
        probe.get(offset..offset + 2)?.try_into().ok()?,
    ))
}

/// UNIT: little-endian `u16` at byte `offset`; None if the probe is too short.
pub(super) fn read_le16(probe: &[u8], offset: usize) -> Option<u16> {
    Some(u16::from_le_bytes(
        probe.get(offset..offset + 2)?.try_into().ok()?,
    ))
}

/// UNIT: big-endian `u32` at byte `offset`; None if the probe is too short.
pub(super) fn read_be32(probe: &[u8], offset: usize) -> Option<u32> {
    Some(u32::from_be_bytes(
        probe.get(offset..offset + 4)?.try_into().ok()?,
    ))
}

/// UNIT: little-endian `u32` at byte `offset`; None if the probe is too short.
pub(super) fn read_le32(probe: &[u8], offset: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        probe.get(offset..offset + 4)?.try_into().ok()?,
    ))
}

/// Whether `probe[offset..offset + needle.len()]` exists and equals `needle`; false when
/// out of range.
pub(super) fn at(probe: &[u8], offset: usize, needle: &[u8]) -> bool {
    probe
        .get(offset..offset + needle.len())
        .is_some_and(|window| window == needle)
}

/// Whether `probe` starts with `prefix` (`at(probe, 0, prefix)`).
pub(super) fn starts_with(probe: &[u8], prefix: &[u8]) -> bool {
    at(probe, 0, prefix)
}

/// Whether `needle` occurs anywhere in `probe`. CONTRACT: `needle` must be non-empty
/// (`slice::windows(0)` panics); every caller passes a non-empty literal.
pub(super) fn contains(probe: &[u8], needle: &[u8]) -> bool {
    probe.windows(needle.len()).any(|window| window == needle)
}

/// Ogg page carrying sound: `OggS` at 0 and `probe` contains any of `vorbis`, `OpusHead`,
/// `Speex` or `fLaC` (plain substring search anywhere in the probe).
///
/// ORDER: the Theora video signature (`ogv`/`ogm`) precedes this one in
/// `src/formats/content_type/signatures.rs::SIGNATURES`; a file containing both `theora` and
/// `vorbis` therefore classifies as video first.
pub(super) fn is_ogg_sound(probe: &[u8]) -> bool {
    starts_with(probe, b"OggS")
        && (contains(probe, b"vorbis")
            || contains(probe, b"OpusHead")
            || contains(probe, b"Speex")
            || contains(probe, b"fLaC"))
}

/// GUARD for `.pdb` (`src/formats/content_type/probe.rs::GUARDS`): a Palm OS database
/// returns `Content::Kind(Libre)` (the render engine's AportisDoc/PalmDoc filters); a
/// Microsoft program database or anything else returns `Content::Foreign` - never
/// `Content::Unknown`, so the name never decides and no engine is started.
///
/// GOTCHA: a Mobipocket `.pdb` never reaches this guard: `BOOK` at 60, `MOBI` at 64 and
/// record count > 0 match `is_mobipocket` in
/// `src/formats/content_type/signatures.rs::SIGNATURES` first and classify as
/// `Content::Kind(Calibre)`.
pub(super) fn palm_ebook_or_program_database(probe: &[u8]) -> Content {
    if is_program_database(probe) {
        return Content::Foreign;
    }

    if is_palm_database(probe) {
        Content::Kind(PreviewType::Libre)
    } else {
        Content::Foreign
    }
}

/// Microsoft program database (MSF debug container): literal prefix `Microsoft C/C++ MSF
/// 7.00` or `Microsoft C/C++ program database 2.00` at 0.
pub(super) fn is_program_database(probe: &[u8]) -> bool {
    starts_with(probe, b"Microsoft C/C++ MSF 7.00")
        || starts_with(probe, b"Microsoft C/C++ program database 2.00")
}

/// Palm OS database header: probe >= 78 bytes, big-endian record count at 76 > 0, and both
/// the 4-byte type (60..64) and creator (64..68) pass `is_palm_tag`. No magic: only these
/// header fields are checked (the format is name + type/creator + dates + record list).
pub(super) fn is_palm_database(probe: &[u8]) -> bool {
    // Fixed header prefix: name (0..32) and fields through the record count (76..78).
    const HEADER_BYTES: usize = 78;

    let Some(header) = probe.get(..HEADER_BYTES) else {
        return false;
    };

    let records = u16::from_be_bytes([header[76], header[77]]);

    records > 0 && is_palm_tag(&header[60..64]) && is_palm_tag(&header[64..68])
}

/// Palm database identifier: first byte ASCII alphabetic, all four bytes ASCII graphic
/// (`0x21..=0x7E`) - the shape shared by `TEXt`, `BOOK`, `DATA` and other registered tags.
pub(super) fn is_palm_tag(tag: &[u8]) -> bool {
    tag.first().is_some_and(|byte| byte.is_ascii_alphabetic())
        && tag.iter().all(|byte| byte.is_ascii_graphic())
}

/// Mobipocket/Kindle book: Palm database with `BOOK` at 60, `MOBI` at 64 and big-endian
/// record count at 76 > 0. Covers the `[calibre]` names `azw`, `azw3`, `azw4`, `mobi`, `prc`
/// (`src/formats/content_type/signatures.rs::SIGNATURES`).
pub(super) fn is_mobipocket(probe: &[u8]) -> bool {
    at(probe, 60, b"BOOK")
        && at(probe, 64, b"MOBI")
        && read_be16(probe, 76).is_some_and(|records| records > 0)
}

/// FictionBook: optional UTF-8 BOM, then `<?xml` at the start and `<FictionBook` anywhere
/// in the probe (case-sensitive). Both halves are required because `<?xml` matches every
/// XML file.
pub(super) fn is_fictionbook(probe: &[u8]) -> bool {
    let body = probe.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(probe);

    starts_with(body, b"<?xml") && contains(body, b"<FictionBook")
}

/// DjVu document: `AT&TFORM` at 0 and form type at 8..12 `DJVU` (single page), `DJVM`
/// (multi-page) or `DJVI` (included page).
pub(super) fn is_djvu(probe: &[u8]) -> bool {
    starts_with(probe, b"AT&TFORM")
        && matches!(
            probe.get(8..12),
            Some([b'D', b'J', b'V', b'M' | b'U' | b'I'])
        )
}

// ---- GUARDS helpers for names a language and a format share
// ---- (src/formats/content_type/probe.rs::GUARDS)

/// Whether the probe looks like text: non-empty and contains no NUL byte. Used to settle
/// names shared by a text format and a binary one (`.vhd`, `.dif`). GOTCHA: UTF-16 text
/// contains NULs and would read as binary; no shared name is expected in UTF-16.
fn reads_as_text(probe: &[u8]) -> bool {
    !probe.is_empty() && !probe.contains(&0)
}

/// Returns `Content::Kind(kind)` when the probe reads as text, else `Content::Unknown` so
/// the name order (`src/formats/routing.rs::CLAIMS`) decides: for `.vhd` the listing engine
/// (Peazip) is asked before Text; for `.dif` the video claim (FFmpeg lists) before Libre.
fn text_head_or(probe: &[u8], kind: PreviewType) -> Content {
    if reads_as_text(probe) {
        Content::Kind(kind)
    } else {
        Content::Unknown
    }
}

/// GUARD for `.vhd` (`src/formats/content_type/probe.rs::GUARDS`): a VHDL source (text
/// head) gives `Content::Kind(Text)`, otherwise `Content::Unknown` so the name decides.
///
/// WHY: `[peazip]` (listing engine) and `[text]` both carry `vhd`;
/// `src/formats/routing.rs::CLAIMS` asks Peazip before Text, so a binary disk image keeps
/// Peazip. A dynamic VHD's `conectix` head
/// is caught earlier by the `vhd` signature in
/// `src/formats/content_type/signatures.rs::SIGNATURES` and returns `Unknown` because its
/// name agrees; a fixed VHD's raw head contains NUL bytes and fails `reads_as_text`.
pub(super) fn vhdl_source_or_disk_image(probe: &[u8]) -> Content {
    text_head_or(probe, PreviewType::Text)
}

/// GUARD for `.dif` (`src/formats/content_type/probe.rs::GUARDS`): a DIF spreadsheet (text
/// head) gives `Content::Kind(Libre)` (render engine), else `Content::Unknown` so the name
/// decides.
///
/// WHY: `[ffmpeg]` (FFmpeg video lists) and `[libre]` both carry `dif`;
/// `src/formats/routing.rs::CLAIMS` asks the video claim before Libre, so a DV stream keeps
/// the video answer. A DV stream's
/// `1F 07 00 3F` head matches the `dv`/`dif` signature in
/// `src/formats/content_type/signatures.rs::SIGNATURES` before this guard is reached
/// (`src/formats/content_type/probe.rs::read` asks signatures first).
pub(super) fn spreadsheet_or_dv_stream(probe: &[u8]) -> Content {
    text_head_or(probe, PreviewType::Libre)
}
