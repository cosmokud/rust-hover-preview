use crate::config::config::decode_budget_bytes;
use std::fs::File;
use std::io::{Read, Seek, SeekFrom};
use std::path::Path;

/// `cmap` and `name` table payloads extracted from whichever container the file is (sfnt, WOFF,
/// WOFF2, or one TTC face), plus TTC face metadata.
pub(super) struct Tables {
    /// Raw `cmap` table bytes (uncompressed, as the font wrote it), if present.
    pub(super) cmap: Option<Vec<u8>>,
    /// Raw `name` table bytes, if present.
    pub(super) name: Option<Vec<u8>>,
    /// Faces in the file: `1` for non-collections, the TTC face count otherwise.
    pub(super) faces: usize,
    /// 0-based index of the TTC face these tables came from; `0` for single-face files.
    pub(super) face: usize,
}

/// Extract `Tables` by magic bytes (`ttcf`, `wOFF`, `wOF2`, or an sfnt version), never by file
/// extension. `face` is the 0-based TTC face index, ignored by single-face containers; unknown
/// leading bytes -> `None`.
pub(super) fn tables_of(bytes: &[u8], face: usize) -> Option<Tables> {
    let version = bytes.get(..4)?;

    if version == b"ttcf" {
        return collection_tables(bytes, face);
    }
    if version == b"wOFF" {
        return woff_tables(bytes);
    }
    if version == b"wOF2" {
        return woff2_tables(bytes);
    }
    if is_sfnt_version(version) {
        return sfnt_tables(bytes, 0);
    }

    None
}

/// True for sfnt version tags: `b"\x00\x01\x00\x00"` (TrueType), `OTTO` (CFF), `true`, `typ1`.
fn is_sfnt_version(bytes: &[u8]) -> bool {
    bytes == b"\x00\x01\x00\x00" || bytes == b"OTTO" || bytes == b"true" || bytes == b"typ1"
}

/// Read `cmap` and `name` from the sfnt table directory at byte offset `at` (whole file or one TTC
/// face); `faces: 1, face: 0`.
fn sfnt_tables(bytes: &[u8], at: usize) -> Option<Tables> {
    Some(Tables {
        cmap: table(bytes, at, b"cmap").map(<[u8]>::to_vec),
        name: table(bytes, at, b"name").map(<[u8]>::to_vec),
        faces: 1,
        face: 0,
    })
}

/// Locate `tag` in the sfnt table directory at `at` and return its bytes. Layout: `numTables` u16
/// at `at + 4`, then 16-byte records (`tag`, checksum, offset u32, length u32) from `at + 12`.
/// `None` if absent or the slice is out of bounds.
fn table<'a>(bytes: &'a [u8], at: usize, tag: &[u8; 4]) -> Option<&'a [u8]> {
    let count = be_u16(bytes, at + 4)? as usize;

    for index in 0..count {
        let record = at + 12 + index * 16;
        if bytes.get(record..record + 4)? != tag {
            continue;
        }

        let offset = be_u32(bytes, record + 8)? as usize;
        let length = be_u32(bytes, record + 12)? as usize;

        return bytes.get(offset..offset.checked_add(length)?);
    }

    None
}

/// Read `cmap`/`name` from a TTC face: header tag `ttcf` (4), `numFonts` u32 at 8, face offsets u32
/// at `12 + 4*i`. `face` is clamped to `faces - 1` — INVARIANT: same clamp as `collection_face`,
/// so the specimen and the extracted face are the same face. `faces == 0` -> `None`.
fn collection_tables(bytes: &[u8], face: usize) -> Option<Tables> {
    let faces = be_u32(bytes, 8)? as usize;
    if faces == 0 {
        return None;
    }

    let at = face.min(faces - 1);
    let mut tables = sfnt_tables(bytes, be_u32(bytes, 12 + at * 4)? as usize)?;
    tables.faces = faces;
    tables.face = at;

    Some(tables)
}

/// Read `cmap`/`name` from a WOFF 1.0 container: `numTables` u16 at 12, 20-byte records from 44
/// (`tag`, offset u32, `compLength` u32, `origLength` u32, checksum); each needed table inflated by
/// `inflate`; other tables skipped.
fn woff_tables(bytes: &[u8]) -> Option<Tables> {
    let count = be_u16(bytes, 12)? as usize;
    let mut cmap = None;
    let mut name = None;

    for index in 0..count {
        let record = 44 + index * 20;
        let tag = bytes.get(record..record + 4)?;
        if tag != b"cmap" && tag != b"name" {
            continue;
        }

        let offset = be_u32(bytes, record + 4)? as usize;
        let stored = be_u32(bytes, record + 8)? as usize;
        let original = be_u32(bytes, record + 12)? as usize;
        let data = bytes.get(offset..offset.checked_add(stored)?)?;
        let table = inflate(data, stored, original)?;

        if tag == b"cmap" {
            cmap = Some(table);
        } else {
            name = Some(table);
        }
    }

    Some(Tables {
        cmap,
        name,
        faces: 1,
        face: 0,
    })
}

/// Recover one WOFF table: `stored >= original` means stored uncompressed (copy `data`); otherwise
/// zlib-inflate it, rejecting `original > decode_budget_bytes()`, reading at most `original + 1`
/// bytes; `None` on inflate error or output longer than `original`.
fn inflate(data: &[u8], stored: usize, original: usize) -> Option<Vec<u8>> {
    if stored >= original {
        return Some(data.to_vec());
    }

    if original as u64 > decode_budget_bytes() {
        return None;
    }

    let mut table = Vec::new();
    flate2::read::ZlibDecoder::new(data)
        .take(original as u64 + 1)
        .read_to_end(&mut table)
        .ok()?;

    (table.len() <= original).then_some(table)
}

/// WOFF2 known-table tags: low 6 bits of a directory flag byte index this 63-entry list
/// (0..=62); value `63` means the 4-byte tag follows the flag byte.
pub(super) const WOFF2_KNOWN_TAGS: [&[u8; 4]; 63] = [
    b"cmap", b"head", b"hhea", b"hmtx", b"maxp", b"name", b"OS/2", b"post", b"cvt ", b"fpgm",
    b"glyf", b"loca", b"prep", b"CFF ", b"VORG", b"EBDT", b"EBLC", b"gasp", b"hdmx", b"kern",
    b"LTSH", b"PCLT", b"VDMX", b"vhea", b"vmtx", b"BASE", b"GDEF", b"GPOS", b"GSUB", b"EBSC",
    b"JSTF", b"MATH", b"CBDT", b"CBLC", b"COLR", b"CPAL", b"SVG ", b"sbix", b"acnt", b"avar",
    b"bdat", b"bloc", b"bsln", b"cvar", b"fdsc", b"feat", b"fmtx", b"fvar", b"gvar", b"hsty",
    b"just", b"lcar", b"mort", b"morx", b"opbd", b"prop", b"trak", b"Zapf", b"Silf", b"Glat",
    b"Gloc", b"Feat", b"Sill",
];

/// WOFF2 container: `numTables` u16 at 12, `totalCompressedSize` u32 at 20, directory at 48, then
/// one Brotli stream holding all table bodies in directory order.
///
/// The stream is decompressed by `decompress` only up to the end of the last needed table
/// (`needed`) and only if `needed <= decode_budget_bytes()` — the same budget ceiling as `.svgz`
/// inflation (`src/readers/svg_preview.rs::read_document`) and decoded animation frames.
/// GOTCHA: flag byte low 6 bits = tag index (63 = 4-byte tag follows), high 2 bits = transform
/// version: `glyf`/`loca` are transformed at version 0 and raw at 3, every other table is
/// transformed at version != 0, and a transformed table carries a second `base128` stream length.
///
/// Nothing is reconstructed: outline/`hmtx` transforms are ignored, only `cmap` and `name` are
/// sliced out, and those tables are never transformed in WOFF2.
fn woff2_tables(bytes: &[u8]) -> Option<Tables> {
    let count = be_u16(bytes, 12)? as usize;
    let compressed_size = be_u32(bytes, 20)? as usize;

    let mut offset = 48;
    let mut stream_at = 0usize;
    let mut cmap = None;
    let mut name = None;

    for _ in 0..count {
        let flag = *bytes.get(offset)?;
        offset += 1;

        let index = (flag & 0x3f) as usize;
        let tag: [u8; 4] = if index == 63 {
            let tag = bytes.get(offset..offset + 4)?;
            offset += 4;
            tag.try_into().ok()?
        } else {
            **WOFF2_KNOWN_TAGS.get(index)?
        };

        let original = base128(bytes, &mut offset)? as usize;

        // The two bits above the table's index are the transformation version: `glyf`/`loca`
        // carry transformed data at 0 and raw at 3; every other table is raw at 0 and transformed
        // otherwise. A transformed table's stream length is the second length the directory carries.
        let version = flag >> 6;
        let transformed = match &tag {
            b"glyf" | b"loca" => version == 0,
            _ => version != 0,
        };
        let length = if transformed {
            base128(bytes, &mut offset)? as usize
        } else {
            original
        };

        if &tag == b"cmap" {
            cmap = Some((stream_at, length));
        } else if &tag == b"name" {
            name = Some((stream_at, length));
        }

        stream_at += length;
    }

    let data = bytes.get(offset..offset.checked_add(compressed_size)?)?;
    let needed = cmap
        .iter()
        .chain(name.iter())
        .map(|(at, length)| at + length)
        .max()
        .unwrap_or(0);

    let stream = decompress(data, needed)?;
    let slice = |held: Option<(usize, usize)>| {
        held.and_then(|(at, length)| stream.get(at..at + length))
            .map(<[u8]>::to_vec)
    };

    Some(Tables {
        cmap: slice(cmap),
        name: slice(name),
        faces: 1,
        face: 0,
    })
}

/// WOFF2 `UIntBase128`: 7 bits per byte, most significant group first, high bit = continuation;
/// max 5 bytes, checked `u32` arithmetic.
/// CONTRACT: a leading `0x80` is rejected (spec forbids non-minimal encoding); overflow or > 5
/// bytes -> `None`.
fn base128(bytes: &[u8], at: &mut usize) -> Option<u32> {
    let mut value: u32 = 0;

    for index in 0..5 {
        let byte = *bytes.get(*at)?;
        *at += 1;

        // Spec forbids a leading 0x80 byte (non-minimal encoding); reject it.
        if index == 0 && byte == 0x80 {
            return None;
        }

        value = value.checked_mul(128)?.checked_add((byte & 0x7f) as u32)?;

        if byte & 0x80 == 0 {
            return Some(value);
        }
    }

    None
}

/// Decompress the single WOFF2 Brotli stream just far enough to cover `needed` bytes (end of the
/// last table a specimen reads).
/// CONTRACT: `needed == 0` or `needed > decode_budget_bytes()` -> `None`. Reads at most `needed`
/// bytes in chunks (`Decompressor::new(data, 4096)`), so a decompression bomb is bounded by the
/// budget before more output than `needed` is produced. `None` if the stream ends early, errors,
/// or is not Brotli.
fn decompress(data: &[u8], needed: usize) -> Option<Vec<u8>> {
    if needed == 0 || needed as u64 > decode_budget_bytes() {
        return None;
    }

    let mut reader = brotli_decompressor::Decompressor::new(data, 4096);
    let mut stream = Vec::with_capacity(needed.min(1 << 20));
    let mut buffer = vec![0u8; needed.min(1 << 16)];

    while stream.len() < needed {
        let want = (needed - stream.len()).min(buffer.len());

        match reader.read(&mut buffer[..want]) {
            Ok(0) | Err(_) => break,
            Ok(read) => stream.extend_from_slice(&buffer[..read]),
        }
    }

    (stream.len() >= needed).then_some(stream)
}

/// A font's character map: coverage/`glyph` lookups over the single best `cmap` subtable.
///
/// Formats read: 0 (byte map), 4 (segment map, BMP), 6 (range map), 12 (group map, full Unicode).
/// Subtable ranking (`subtable_score`, then format): full Unicode platforms (3,10 | 0,4..=6) >
/// BMP platforms (3,1 | 0,0..=3) > (3,0) Windows Symbol and (1,0) Mac Roman; other platform/encoding
/// pairs ignored. First subtable wins ties.
pub(super) struct CharacterMap {
    bytes: Vec<u8>,
    offset: usize,
    format: u16,
    symbol: bool,
}

impl CharacterMap {
    /// Pick the highest-weighted readable subtable: weight `score * 4 + {12:3, 4:2, 6:1, 0:0}`;
    /// strict `>` keeps the first on ties. `symbol` is set only for platform 3 / encoding 0.
    /// `None` if no record has a readable platform/format.
    pub(super) fn parse(cmap: &[u8]) -> Option<Self> {
        let count = be_u16(cmap, 2)? as usize;
        let mut chosen: Option<(u32, usize, bool)> = None;

        for index in 0..count {
            let record = 4 + index * 8;
            let platform = be_u16(cmap, record)?;
            let encoding = be_u16(cmap, record + 2)?;
            let offset = be_u32(cmap, record + 4)? as usize;
            let format = be_u16(cmap, offset)?;

            let Some(score) = subtable_score(platform, encoding) else {
                continue;
            };
            // Formats read: 12 (full Unicode), 4 (BMP segments), 6 (range), 0 (byte map); others
            // skipped.
            let weight = match format {
                12 => score * 4 + 3,
                4 => score * 4 + 2,
                6 => score * 4 + 1,
                0 => score * 4,
                _ => continue,
            };

            if chosen.is_none_or(|(best, _, _)| weight > best) {
                chosen = Some((weight, offset, platform == 3 && encoding == 0));
            }
        }

        let (_, offset, symbol) = chosen?;

        Some(Self {
            format: be_u16(cmap, offset)?,
            offset,
            symbol,
            bytes: cmap.to_vec(),
        })
    }

    /// `glyph(character).is_some()`: true when `character` maps to a non-zero glyph.
    pub(super) fn maps(&self, character: char) -> bool {
        self.glyph(u32::from(character)).is_some()
    }

    /// Glyph id for `code`, or `None` if unmapped: glyph id 0 means "no glyph" whatever format
    /// produced it and is turned into `None` here.
    fn glyph(&self, code: u32) -> Option<u16> {
        // Windows Symbol (3,0) maps codes below 0x100 into the Private Use Area at U+F000; shift the
        // lookup code.
        let code = if self.symbol && code < 0x100 {
            code + 0xf000
        } else {
            code
        };

        let glyph = match self.format {
            0 => byte_map_glyph(&self.bytes, self.offset, code)?,
            4 => segment_map_glyph(&self.bytes, self.offset, code)?,
            6 => range_map_glyph(&self.bytes, self.offset, code)?,
            12 => group_map_glyph(&self.bytes, self.offset, code)?,
            _ => return None,
        };

        (glyph != 0).then_some(glyph)
    }

    /// Up to `limit` drawable characters (`drawable` filter) in the subtable's own code order; the
    /// fallback line source for fonts covering no `SAMPLE_LINES`.
    pub(super) fn drawable_codes(&self, limit: usize) -> Vec<char> {
        let mut characters = Vec::new();
        let mut visit = |code: u32| {
            if let Some(character) = drawable(code) {
                characters.push(character);
            }
            characters.len() < limit
        };

        match self.format {
            0 => byte_map_codes(&self.bytes, self.offset, &mut visit),
            4 => segment_map_codes(&self.bytes, self.offset, &mut visit),
            6 => range_map_codes(&self.bytes, self.offset, &mut visit),
            12 => group_map_codes(&self.bytes, self.offset, &mut visit),
            _ => {}
        }

        characters
    }
}

/// Rank of a `cmap` platform/encoding pair: 3 = full Unicode ((3,10), (0,4..=6)); 2 = BMP-only
/// ((3,1), (0,0..=3)); 1 = (3,0) Windows Symbol and (1,0) Mac Roman; `None` = ignored.
fn subtable_score(platform: u16, encoding: u16) -> Option<u32> {
    match (platform, encoding) {
        (3, 10) | (0, 4) | (0, 5) | (0, 6) => Some(3),
        (3, 1) | (0, 3) | (0, 2) | (0, 1) | (0, 0) => Some(2),
        (3, 0) => Some(1),
        (1, 0) => Some(1),
        _ => None,
    }
}

/// Format 4 lookup for a BMP code point (`code > 0xFFFF` -> `None`).
/// Layout: `segCount = segCountX2 / 2` at `offset + 6`; arrays from `offset + 14`: `endCode`,
/// `reservedPad` (2 bytes), `startCode`, `idDelta`, `idRangeOffset` — each `segCount * 2` bytes.
/// Linear walk; segments are ascending, so `code < start` of the first segment ending past it ->
/// `None`. `idRangeOffset == 0` -> `Some(code + idDelta)` (wrapping u16).
/// GOTCHA: `idRangeOffset != 0` reads `glyphIdArray[rangeOffset/2 + code - startCode]` and returns
/// it WITHOUT adding `idDelta` (OpenType specifies `+ idDelta` when the fetched glyph is non-zero).
fn segment_map_glyph(bytes: &[u8], offset: usize, code: u32) -> Option<u16> {
    if code > 0xffff {
        return None;
    }

    let code = code as u16;
    let segments = (be_u16(bytes, offset + 6)? / 2) as usize;
    let end_codes = offset + 14;
    let start_codes = end_codes + segments * 2 + 2;
    let deltas = start_codes + segments * 2;
    let range_offsets = deltas + segments * 2;

    for index in 0..segments {
        let end = be_u16(bytes, end_codes + index * 2)?;
        if code > end {
            continue;
        }

        // The segments are in ascending order, so a code below the start of the one that
        // ends past it is in none of them.
        let start = be_u16(bytes, start_codes + index * 2)?;
        if code < start {
            return None;
        }

        let delta = be_u16(bytes, deltas + index * 2)?;
        let range_offset = be_u16(bytes, range_offsets + index * 2)?;

        if range_offset == 0 {
            return Some(code.wrapping_add(delta));
        }

        // The range offset is measured from its own slot in the idRangeOffset array, not from the
        // table start: `slot + rangeOffset + (code - start) * 2`.
        let at = range_offsets + index * 2 + range_offset as usize + (code - start) as usize * 2;

        return be_u16(bytes, at);
    }

    None
}

/// Format 12 lookup: `numGroups` u32 at `offset + 12`, groups at `offset + 16` (12 bytes each:
/// `startChar`, `endChar`, `startGlyphID`), ascending. Glyph = `startGlyphID + (code - start)`;
/// `None` if not in a group or the result exceeds `u16`.
fn group_map_glyph(bytes: &[u8], offset: usize, code: u32) -> Option<u16> {
    let groups = be_u32(bytes, offset + 12)? as usize;

    for index in 0..groups {
        let at = offset + 16 + index * 12;
        let start = be_u32(bytes, at)?;

        if code < start {
            return None;
        }

        if code <= be_u32(bytes, at + 4)? {
            let glyph = be_u32(bytes, at + 8)? as u64 + (code - start) as u64;
            return u16::try_from(glyph).ok();
        }
    }

    None
}

/// Format 6 lookup: `firstCode` u16 at `offset + 6`, `entryCount` u16 at `offset + 8`, glyph array
/// at `offset + 10`; out of range -> `None`.
fn range_map_glyph(bytes: &[u8], offset: usize, code: u32) -> Option<u16> {
    let first = be_u16(bytes, offset + 6)? as u32;
    let count = be_u16(bytes, offset + 8)? as u32;
    let index = code.checked_sub(first)?;

    if index >= count {
        return None;
    }

    be_u16(bytes, offset + 10 + index as usize * 2)
}

/// Format 0 lookup: 256-byte glyph array at `offset + 6`; `code > 0xFF` -> `None`.
fn byte_map_glyph(bytes: &[u8], offset: usize, code: u32) -> Option<u16> {
    if code > 0xff {
        return None;
    }

    Some(u16::from(*bytes.get(offset + 6 + code as usize)?))
}

/// Whether a code point can appear in a specimen line: valid `char`, not control or whitespace,
/// not a variation selector (U+FE00..=U+FE0F, U+E0100..=U+E01EF).
/// Private-use code points ARE returned: that is all an icon font has, and they only reach a
/// specimen through the fallback (`drawable_codes`), which is used only when no `SAMPLE_LINES`
/// entry is fully covered.
fn drawable(code: u32) -> Option<char> {
    let character = char::from_u32(code)?;

    if character.is_control() || character.is_whitespace() {
        return None;
    }

    let variation = (0xfe00..=0xfe0f).contains(&code) || (0xe0100..=0xe01ef).contains(&code);

    (!variation).then_some(character)
}

/// Walk every mapped BMP code point of a format 4 subtable in segment order, calling `visit(code)`
/// until it returns `false`; skips sentinel `0xFFFF`. Each code is validated through
/// `segment_map_glyph` so enumeration and lookup agree.
fn segment_map_codes(bytes: &[u8], offset: usize, visit: &mut impl FnMut(u32) -> bool) {
    let Some(segments) = be_u16(bytes, offset + 6).map(|value| (value / 2) as usize) else {
        return;
    };
    let end_codes = offset + 14;
    let start_codes = end_codes + segments * 2 + 2;

    for index in 0..segments {
        let (Some(start), Some(end)) = (
            be_u16(bytes, start_codes + index * 2),
            be_u16(bytes, end_codes + index * 2),
        ) else {
            return;
        };

        for code in start..=end {
            // Sentinel segment ends at 0xFFFF; never emit it.
            if code == 0xffff {
                continue;
            }

            match segment_map_glyph(bytes, offset, u32::from(code)) {
                Some(glyph) if glyph != 0 => {}
                _ => continue,
            }

            if !visit(u32::from(code)) {
                return;
            }
        }
    }
}

/// Walk every mapped code point of a format 12 subtable in group order (skips glyph 0); stops when
/// `visit` returns `false`.
fn group_map_codes(bytes: &[u8], offset: usize, visit: &mut impl FnMut(u32) -> bool) {
    let Some(groups) = be_u32(bytes, offset + 12) else {
        return;
    };

    for index in 0..groups as usize {
        let at = offset + 16 + index * 12;
        let (Some(start), Some(end), Some(first)) = (
            be_u32(bytes, at),
            be_u32(bytes, at + 4),
            be_u32(bytes, at + 8),
        ) else {
            return;
        };

        // GOTCHA: a crafted group can claim a huge run; skip groups spanning more than 0x1_0000
        // codepoints so a hover cannot spin.
        if end.saturating_sub(start) > 0x1_0000 {
            continue;
        }

        for code in start..=end {
            if first + (code - start) == 0 {
                continue;
            }
            if !visit(code) {
                return;
            }
        }
    }
}

/// Walk mapped code points of a format 6 subtable (skips glyph 0); stops when `visit` returns
/// `false`.
fn range_map_codes(bytes: &[u8], offset: usize, visit: &mut impl FnMut(u32) -> bool) {
    let Some(first) = be_u16(bytes, offset + 6) else {
        return;
    };
    let Some(count) = be_u16(bytes, offset + 8) else {
        return;
    };

    for index in 0..count {
        if be_u16(bytes, offset + 10 + index as usize * 2) == Some(0) {
            continue;
        }
        if !visit(u32::from(first) + u32::from(index)) {
            return;
        }
    }
}

/// Walk mapped code points 0..=255 of a format 0 subtable (skips glyph 0); stops when `visit`
/// returns `false`.
fn byte_map_codes(bytes: &[u8], offset: usize, visit: &mut impl FnMut(u32) -> bool) {
    for code in 0..256u32 {
        if byte_map_glyph(bytes, offset, code) == Some(0) {
            continue;
        }
        if !visit(code) {
            return;
        }
    }
}

/// Family and optional style from a `name` table: name IDs 1 (family) and 2 (subfamily), highest
/// `name_record_score` wins (strict `>` keeps first on ties); text trimmed, empty and undecodable
/// records skipped. `None` when no non-empty family record exists.
/// Layout: `count` u16 at 2, `stringOffset` u16 at 4, 12-byte records at 6 (platform, encoding,
/// language, `nameID`, length, offset — each u16).
pub(super) fn name_strings(name: &[u8]) -> Option<(String, Option<String>)> {
    let count = be_u16(name, 2)? as usize;
    let storage = be_u16(name, 4)? as usize;

    let mut family: Option<(u32, String)> = None;
    let mut style: Option<(u32, String)> = None;

    for index in 0..count {
        let record = 6 + index * 12;
        let (Some(platform), Some(language), Some(name_id)) = (
            be_u16(name, record),
            be_u16(name, record + 4),
            be_u16(name, record + 6),
        ) else {
            return None;
        };

        if name_id != 1 && name_id != 2 {
            continue;
        }

        let length = be_u16(name, record + 8)? as usize;
        let at = storage + be_u16(name, record + 10)? as usize;
        let Some(bytes) = name.get(at..at + length) else {
            continue;
        };
        let Some(text) = decode_name(platform, bytes) else {
            continue;
        };

        let text = text.trim().to_string();
        if text.is_empty() {
            continue;
        }

        let score = name_record_score(platform, language);
        let held = if name_id == 1 {
            &mut family
        } else {
            &mut style
        };

        if held.as_ref().is_none_or(|(best, _)| score > *best) {
            *held = Some((score, text));
        }
    }

    let (_, family) = family?;

    Some((family, style.map(|(_, style)| style)))
}

/// Name record ranking (encoding ID is not considered): (3, 0x0409) Windows English = 5; (0, _)
/// Unicode = 4; (3, _) other Windows = 3; (1, 0) Mac English = 2; else 1.
fn name_record_score(platform: u16, language: u16) -> u32 {
    match (platform, language) {
        (3, 0x0409) => 5,
        (0, _) => 4,
        (3, _) => 3,
        (1, 0) => 2,
        _ => 1,
    }
}

/// Decode one name string by platform: 0 (Unicode) and 3 (Windows) are big-endian UTF-16
/// (`String::from_utf16_lossy`; a trailing odd byte is dropped); 1 (Mac) maps each byte through
/// `char::from` (Latin-1, not Mac Roman); other platforms -> `None`.
fn decode_name(platform: u16, bytes: &[u8]) -> Option<String> {
    match platform {
        0 | 3 => {
            let units: Vec<u16> = bytes
                .as_chunks::<2>()
                .0
                .iter()
                .map(|pair| u16::from_be_bytes([pair[0], pair[1]]))
                .collect();

            Some(String::from_utf16_lossy(&units))
        }
        1 => Some(bytes.iter().map(|byte| char::from(*byte)).collect()),
        _ => None,
    }
}

/// Locate TTC face `face`: returns `(byte offset of the face's sfnt directory, sfnt version tag)`
/// from the `ttcf` header (`numFonts` u32 at 8, face offsets u32 at `12 + 4*i`; header read is 16
/// bytes).
/// CONTRACT: `face` clamped to `faces - 1` (same clamp as `collection_tables`); `None` if not
/// `ttcf`, `faces == 0`, or any header/offset/version read fails. The version tag decides the
/// extracted extension: `OTTO` -> `otf`, else `ttf` (`browser_source`).
pub(super) fn collection_face(path: &Path, face: usize) -> Option<(usize, [u8; 4])> {
    let mut file = File::open(path).ok()?;
    // Header: tag(4) major(2) minor(2) numFonts(4) faceOffsets[numFonts](4 each) -> 12 + 4*at.
    let mut header = [0u8; 16];
    file.read_exact(&mut header).ok()?;

    if &header[..4] != b"ttcf" {
        return None;
    }

    let faces = u32::from_be_bytes([header[8], header[9], header[10], header[11]]) as usize;
    if faces == 0 {
        return None;
    }

    let mut entry = [0u8; 4];
    file.seek(SeekFrom::Start((12 + face.min(faces - 1) * 4) as u64))
        .ok()?;
    file.read_exact(&mut entry).ok()?;

    let offset = u32::from_be_bytes(entry) as u64;
    file.seek(SeekFrom::Start(offset)).ok()?;

    let mut version = [0u8; 4];
    file.read_exact(&mut version).ok()?;

    Some((offset as usize, version))
}

/// Rebuild one TTC face as a standalone sfnt: sfnt header + this face's 16-byte table records +
/// its tables copied with 4-byte alignment and recomputed offsets.
/// CONTRACT: `face` is the byte offset of the face's directory; `numTables` must be `1..=512`;
/// header binary-search fields set (`searchRange = 2^floor(log2(n)) * 16`, `entrySelector =
/// floor(log2(n))`, `rangeShift = n * 16 - searchRange`); table checksums and the `head` table's
/// `checkSumAdjustment` are copied verbatim, not recomputed. `None` on any out-of-bounds slice.
pub(super) fn extract_face(bytes: &[u8], face: usize) -> Option<Vec<u8>> {
    let version = bytes.get(face..face + 4)?;
    let count = be_u16(bytes, face + 4)? as usize;

    if count == 0 || count > 512 {
        return None;
    }

    let mut records = Vec::with_capacity(count * 16);
    let mut data = Vec::new();

    for index in 0..count {
        let record = face + 12 + index * 16;
        let tag = bytes.get(record..record + 4)?;
        let checksum = be_u32(bytes, record + 4)?;
        let offset = be_u32(bytes, record + 8)? as usize;
        let length = be_u32(bytes, record + 12)? as usize;
        let table = bytes.get(offset..offset.checked_add(length)?)?;

        // Copy tag/checksum/length verbatim; new offset = header + directory + data.len(); pad
        // data to a 4-byte boundary.
        records.extend_from_slice(tag);
        records.extend_from_slice(&checksum.to_be_bytes());
        records.extend_from_slice(&((12 + count * 16 + data.len()) as u32).to_be_bytes());
        records.extend_from_slice(&(length as u32).to_be_bytes());

        data.extend_from_slice(table);
        while !data.len().is_multiple_of(4) {
            data.push(0);
        }
    }

    let mut font = Vec::with_capacity(12 + count * 16 + data.len());
    font.extend_from_slice(version);

    // Binary-search fields: `power = 2^floor(log2(count))`, `selector = floor(log2(count))`.
    let mut power = 1usize;
    let mut selector = 0u16;
    while power * 2 <= count {
        power *= 2;
        selector += 1;
    }

    font.extend_from_slice(&(count as u16).to_be_bytes());
    font.extend_from_slice(&((power * 16) as u16).to_be_bytes());
    font.extend_from_slice(&selector.to_be_bytes());
    font.extend_from_slice(&((count * 16 - power * 16) as u16).to_be_bytes());
    font.extend_from_slice(&records);
    font.extend_from_slice(&data);

    Some(font)
}

/// FNV-1a 64-bit hash of the Unicode-lowercased lossy path string (`0xcbf29ce484222325` offset
/// basis, `0x100000001b3` prime, wrapping).
/// WHY: stable, filename-safe token for an extracted face; a font's own name can carry characters a
/// filename cannot.
pub(super) fn path_hash(path: &Path) -> u64 {
    let mut hash: u64 = 0xcbf2_9ce4_8422_2325;

    for byte in path.to_string_lossy().to_lowercase().as_bytes() {
        hash ^= u64::from(*byte);
        hash = hash.wrapping_mul(0x0000_0100_0000_01b3);
    }

    hash
}

/// File mtime in milliseconds since `UNIX_EPOCH` (`0` when metadata or mtime is unreadable),
/// used as the version token in an extracted face's filename so an edited font cannot reuse a
/// cached face.
pub(super) fn file_stamp(path: &Path) -> u64 {
    std::fs::metadata(path)
        .and_then(|meta| meta.modified())
        .ok()
        .and_then(|modified| modified.duration_since(std::time::UNIX_EPOCH).ok())
        .map(|since| since.as_millis() as u64)
        .unwrap_or(0)
}

fn be_u16(bytes: &[u8], at: usize) -> Option<u16> {
    let value = bytes.get(at..at + 2)?;

    Some(u16::from_be_bytes([value[0], value[1]]))
}

fn be_u32(bytes: &[u8], at: usize) -> Option<u32> {
    let value = bytes.get(at..at + 4)?;

    Some(u32::from_be_bytes([value[0], value[1], value[2], value[3]]))
}
