//! Source-file text loading for the text preview: bounded read, encoding detection/decode, tab
//! expansion, plus the two markup reducers — `strip_rtf` and ANSI SGR (`push_ansi_spans`).
//!
//! CONTRACT: `read_source` returns `None` for non-text bytes (renamed archive/executable) and
//! `Some` with an empty `text` for an empty file. Decode order: BOM (UTF-8 / UTF-16 LE / BE),
//! NUL-probe UTF-16, UTF-8, truncated UTF-8 retry, no-NUL UTF-16 (non-ANSI extensions only),
//! mostly-control refusal, then legacy code page (`LegacyEncoding`).

use super::document::{extension_of, wants_ansi, Span};
use crate::text::text_paint::{blend, readable, rgb, TextStyle};
use crate::text::text_theme::LoadedTheme;
use std::fs::File;
use std::io::Read;
use std::path::Path;

/// Byte cap on a source read. UNIT: 2 MiB; `read_source` reads `READ_LIMIT_BYTES + 1` to detect
/// truncation (sets `SourceText::truncated`), then truncates the buffer before decode.
const READ_LIMIT_BYTES: u64 = 2 * 1024 * 1024;
const TAB_WIDTH: usize = 4;
/// A decoded file with tabs expanded and `\r` stripped: `text` plus whether the read hit
/// `READ_LIMIT_BYTES`. Consumers index lines by offset in `text`
/// (`src/text/text_preview/document.rs::line_starts`) rather than copying them out.
pub(super) struct SourceText {
    pub(super) text: String,
    pub(super) truncated: bool,
}

/// Read `path` up to `READ_LIMIT_BYTES`, decode with the extension's legacy encoding
/// (`legacy_encoding`), expand tabs and strip `\r`. `None` if open/read fails or bytes are not
/// text (`decode_text`).
pub(super) fn read_source(path: &Path) -> Option<SourceText> {
    let file = File::open(path).ok()?;
    let mut bytes = Vec::new();
    let mut limited = file.take(READ_LIMIT_BYTES + 1);
    limited.read_to_end(&mut bytes).ok()?;

    let truncated = bytes.len() as u64 > READ_LIMIT_BYTES;
    bytes.truncate(READ_LIMIT_BYTES as usize);

    let text = decode_text(&bytes, legacy_encoding(&extension_of(path)), truncated)?;
    let text = expand_tabs(&text);

    Some(SourceText { text, truncated })
}

/// Legacy single-byte fallback for files with no BOM and no valid UTF-8/UTF-16 reading.
/// `Cp437` for ANSI-art extensions
/// (`src/text/text_preview/document.rs::wants_ansi`: `nfo`/`ans`/`asc`/`diz`), else
/// `Windows1252`.
#[derive(Clone, Copy)]
enum LegacyEncoding {
    Windows1252,
    Cp437,
}

fn legacy_encoding(extension: &str) -> LegacyEncoding {
    if wants_ansi(extension) {
        LegacyEncoding::Cp437
    } else {
        LegacyEncoding::Windows1252
    }
}

/// Decode raw file bytes to text. ORDER: empty -> `Some("")`; UTF-8 BOM (lossy); UTF-16 BOM
/// LE/BE; NUL probe in the first 8192 bytes -> `decode_utf16_without_mark`; valid UTF-8 unless
/// mostly control or `Cp437`; if truncated, UTF-8 retry minus 4 bytes; non-`Cp437` UTF-16 without
/// mark retry; mostly-control UTF-8 -> `None`; else `decode_legacy`.
/// `None` means the bytes are not text (renamed archive/executable stays out of the renderer).
fn decode_text(bytes: &[u8], legacy: LegacyEncoding, truncated: bool) -> Option<String> {
    if bytes.is_empty() {
        return Some(String::new());
    }

    if bytes.starts_with(&[0xEF, 0xBB, 0xBF]) {
        return Some(String::from_utf8_lossy(&bytes[3..]).into_owned());
    }

    if bytes.starts_with(&[0xFF, 0xFE]) || bytes.starts_with(&[0xFE, 0xFF]) {
        return Some(decode_utf16(&bytes[2..], bytes[0] == 0xFE));
    }

    // NULs are checked before UTF-8 because NUL is valid UTF-8: a BOM-less UTF-16 file and a
    // renamed executable both decode as UTF-8 text holding NULs, neither a page to show.
    // UNIT: probe is the first 8192 bytes only.
    if bytes[..bytes.len().min(8192)].contains(&0) {
        return decode_utf16_without_mark(bytes);
    }

    if let Ok(text) = std::str::from_utf8(bytes) {
        // Valid UTF-8 is not a page: mostly-control decode is a binary that happened to pass.
        // Exempt: `Cp437` (ANSI art's own escapes are controls) and BOM-less UTF-16 that decodes
        // here as UTF-8 holding control chars — falls through to the UTF-16 retry below, then to
        // the mostly-control refusal.
        if matches!(legacy, LegacyEncoding::Cp437) || !is_mostly_control(text) {
            return Some(text.to_string());
        }
    }

    // The byte cap can split a multi-byte UTF-8 char; dropping the last 4 bytes (max UTF-8 char
    // length) lands on a boundary so a long UTF-8 file is not mistaken for legacy-encoded.
    if truncated {
        let head = &bytes[..bytes.len().saturating_sub(4)];
        if let Ok(text) = std::str::from_utf8(head) {
            return Some(text.to_string());
        }
    }

    // Reached when the UTF-8 branch refused (invalid UTF-8 or mostly control), the truncated retry
    // did not return, and the extension is not ANSI art: retry as BOM-less UTF-16
    // (`decode_utf16_without_mark`), which catches East Asian UTF-16 pages with no ASCII (and
    // therefore no NUL byte) and no BOM.
    if !matches!(legacy, LegacyEncoding::Cp437) {
        if let Some(text) = decode_utf16_without_mark(bytes) {
            return Some(text);
        }
    }

    // Valid UTF-8 that is mostly control characters, and nothing decoded as UTF-16: binary.
    if let Ok(text) = std::str::from_utf8(bytes) {
        if is_mostly_control(text) {
            return None;
        }
    }

    Some(decode_legacy(bytes, legacy))
}

/// Whether more than 10% of the first 8192 chars are control characters other than `\t`/`\n`/`\r`
/// (`controls * 10 > probe.len()`); empty probe is not mostly control. Used to reject binaries
/// that decode as valid UTF-8.
fn is_mostly_control(text: &str) -> bool {
    let probe: Vec<char> = text.chars().take(8192).collect();
    if probe.is_empty() {
        return false;
    }

    let controls = probe
        .iter()
        .filter(|character| character.is_control() && !matches!(character, '\t' | '\n' | '\r'))
        .count();

    controls * 10 > probe.len()
}

fn decode_utf16(bytes: &[u8], big_endian: bool) -> String {
    let units: Vec<u16> = bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| {
            if big_endian {
                u16::from_be_bytes([pair[0], pair[1]])
            } else {
                u16::from_le_bytes([pair[0], pair[1]])
            }
        })
        .collect();

    String::from_utf16_lossy(&units)
}

/// BOM-less UTF-16 detection and decode from NUL placement. CONTRACT: `None` unless
/// `bytes.len()` is even and the even-truncated first-8192-byte probe is >= 4 bytes.
///
/// - NULs present: a UTF-16 ASCII char has its high zero byte on one side of every pair; that side
///   gives the endianness (`zeros_even > zeros_odd` -> big-endian). If more than 20% of NULs are
///   on the minority side (`min * 5 > zeros`), binary -> `None`. Decoded text must pass `is_a_page`.
/// - No NULs: no ASCII anywhere -> assume little-endian, decode and require `reads_as_east_asian`
///   (rejects GBK/Shift-JIS bytes reinterpreted as UTF-16).
///
/// The page checks keep bytes that merely look like UTF-16 out (`is_a_page` / `reads_as_east_asian`).
fn decode_utf16_without_mark(bytes: &[u8]) -> Option<String> {
    let probe = &bytes[..bytes.len().min(8192) / 2 * 2];
    if probe.len() < 4 || !bytes.len().is_multiple_of(2) {
        return None;
    }

    let mut zeros_even = 0usize;
    let mut zeros_odd = 0usize;
    for (index, byte) in probe.iter().enumerate() {
        if *byte == 0 {
            if index % 2 == 0 {
                zeros_even += 1;
            } else {
                zeros_odd += 1;
            }
        }
    }

    let zeros = zeros_even + zeros_odd;
    if zeros > 0 {
        // More than 20% of NULs on the minority side (`min * 5 > zeros`): not UTF-16 text.
        if zeros_even.min(zeros_odd) * 5 > zeros {
            return None;
        }

        let big_endian = zeros_even > zeros_odd;
        let text = decode_utf16(bytes, big_endian);
        return is_a_page(&text).then_some(text);
    }

    // No NUL anywhere: no ASCII anywhere. Assume East Asian text, little-endian; the decode must
    // pass `reads_as_east_asian`.
    let text = decode_utf16(bytes, false);
    reads_as_east_asian(&text).then_some(text)
}

/// Whether decoded UTF-16 is a plausible text page: at least 2 chars and none in the reject set
/// (`0x00..=0x08`, `0x0B`, `0x0C`, `0x0E..=0x1F`, `0x7F..=0x9F`, private use `0xE000..=0xF8FF`,
/// `0xFFFD..=0xFFFF`). Unpaired surrogates become U+FFFD via `from_utf16_lossy` and are rejected.
/// Allowed controls: `\t` (0x09), `\n` (0x0A), `\r` (0x0D).
fn is_a_page(text: &str) -> bool {
    if text.chars().count() < 2 {
        return false;
    }

    !text.chars().any(|character| {
        let point = character as u32;
        matches!(
            point,
            0x0000..=0x0008 | 0x000B | 0x000C | 0x000E..=0x001F | 0x007F..=0x009F
                | 0xE000..=0xF8FF | 0xFFFD..=0xFFFF
        )
    })
}

/// Whether decoded text reads as an East Asian page: `\t`/`\n`/`\r` skipped; every other char in
/// `EAST_ASIAN` ranges or `0x2000..=0x206F` (general punctuation); at least 6 chars and at least 4
/// distinct. Covers CJK radicals, kana, hangul, bopomofo, ideographs, compat/fullwidth/halfwidth
/// forms.
fn reads_as_east_asian(text: &str) -> bool {
    const EAST_ASIAN: [(u32, u32); 11] = [
        (0x2E80, 0x303F), // CJK radicals, Kangxi, CJK symbols and punctuation
        (0x3040, 0x312F), // hiragana, katakana, bopomofo
        (0x3130, 0x318F), // hangul compatibility jamo
        (0x3200, 0x33FF), // enclosed CJK, CJK compatibility
        (0x3400, 0x4DBF), // CJK extension A
        (0x4E00, 0x9FFF), // CJK unified ideographs
        (0xAC00, 0xD7AF), // hangul syllables
        (0xF900, 0xFAFF), // CJK compatibility ideographs
        (0xFE30, 0xFE4F), // CJK compatibility forms
        (0xFF01, 0xFF5E), // fullwidth forms
        (0xFF61, 0xFFDC), // halfwidth katakana
    ];

    let mut characters = 0usize;
    let mut distinct = std::collections::HashSet::new();
    for character in text.chars() {
        if matches!(character, '\t' | '\n' | '\r') {
            continue;
        }
        let point = character as u32;
        // `0x2000..=0x206F` general punctuation is also accepted (ideographic space U+3000 is in
        // the `0x2E80..=0x303F` range above).
        let east_asian = EAST_ASIAN
            .iter()
            .any(|(low, high)| (*low..=*high).contains(&point))
            || (0x2000..=0x206F).contains(&point);
        if !east_asian {
            return false;
        }
        characters += 1;
        distinct.insert(character);
    }

    // Thresholds: at least 6 chars and 4 distinct (a couple of byte pairs is coincidence, not a page).
    characters >= 6 && distinct.len() >= 4
}

/// Decode bytes with `encoding`: Windows-1252 equals Latin-1 outside `0x80..=0x9F` (own table
/// there), CP437 uses its own table for `0x80..=0xFF`; both map `0x00..=0x7F` as ASCII.
fn decode_legacy(bytes: &[u8], encoding: LegacyEncoding) -> String {
    bytes
        .iter()
        .map(|byte| match encoding {
            LegacyEncoding::Windows1252 => cp1252_char(*byte),
            LegacyEncoding::Cp437 => cp437_char(*byte),
        })
        .collect()
}

/// Windows-1252 char for `byte`: ASCII `0x00..=0x7F`, `HIGH[byte - 0x80]` for `0x80..=0x9F`
/// (undefined bytes 0x81/0x8D/0x8F/0x90/0x9D map to U+FFFD), Latin-1 `0xA0..=0xFF`.
fn cp1252_char(byte: u8) -> char {
    const HIGH: [char; 32] = [
        '\u{20AC}', '\u{FFFD}', '\u{201A}', '\u{0192}', '\u{201E}', '\u{2026}', '\u{2020}',
        '\u{2021}', '\u{02C6}', '\u{2030}', '\u{0160}', '\u{2039}', '\u{0152}', '\u{FFFD}',
        '\u{017D}', '\u{FFFD}', '\u{FFFD}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}',
        '\u{2022}', '\u{2013}', '\u{2014}', '\u{02DC}', '\u{2122}', '\u{0161}', '\u{203A}',
        '\u{0153}', '\u{FFFD}', '\u{017E}', '\u{0178}',
    ];

    match byte {
        0x00..=0x7F => byte as char,
        0x80..=0x9F => HIGH[(byte - 0x80) as usize],
        _ => byte as char,
    }
}

/// CP437 char for `byte`: ASCII `0x00..=0x7F`, else `HIGH[byte - 0x80]` (table covers
/// `0x80..=0xFF` in byte order; 0xFF is NBSP).
fn cp437_char(byte: u8) -> char {
    const HIGH: [char; 128] = [
        'Ç', 'ü', 'é', 'â', 'ä', 'à', 'å', 'ç', 'ê', 'ë', 'è', 'ï', 'î', 'ì', 'Ä', 'Å', 'É', 'æ',
        'Æ', 'ô', 'ö', 'ò', 'û', 'ù', 'ÿ', 'Ö', 'Ü', '¢', '£', '¥', '₧', 'ƒ', 'á', 'í', 'ó', 'ú',
        'ñ', 'Ñ', 'ª', 'º', '¿', '⌐', '¬', '½', '¼', '¡', '«', '»', '░', '▒', '▓', '│', '┤', '╡',
        '╢', '╖', '╕', '╣', '║', '╗', '╝', '╜', '╛', '┐', '└', '┴', '┬', '├', '─', '┼', '╞', '╟',
        '╚', '╔', '╩', '╦', '╠', '═', '╬', '╧', '╨', '╤', '╥', '╙', '╘', '╒', '╓', '╫', '╪', '┘',
        '┌', '█', '▄', '▌', '▐', '▀', 'α', 'ß', 'Γ', 'π', 'Σ', 'σ', 'µ', 'τ', 'Φ', 'Θ', 'Ω', 'δ',
        '∞', 'φ', 'ε', '∩', '≡', '±', '≥', '≤', '⌠', '⌡', '÷', '≈', '°', '∙', '·', '√', 'ⁿ', '²',
        '■', '\u{00A0}',
    ];

    match byte {
        0x00..=0x7F => byte as char,
        _ => HIGH[(byte - 0x80) as usize],
    }
}

/// Expand raw-source `\t` to 4-column tab stops (`TAB_WIDTH`), counting chars in `column`; `\n`
/// resets the column, every `\r` is dropped so CRLF and LF read identically.
/// Consumers (highlighter, Markdown parser, layout) then see identical columns.
/// GOTCHA: `strip_rtf` runs later and emits `\t` for `\tab`/`\cell`, so RTF text can still hold tabs.
fn expand_tabs(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut column = 0usize;

    for character in text.chars() {
        match character {
            '\t' => {
                let spaces = TAB_WIDTH - (column % TAB_WIDTH);
                for _ in 0..spaces {
                    out.push(' ');
                }
                column += spaces;
            }
            '\n' => {
                out.push('\n');
                column = 0;
            }
            '\r' => {}
            _ => {
                out.push(character);
                column += 1;
            }
        }
    }

    out
}

// ----------------------------------------------------------------------- RTF

/// RTF destination control words whose groups are skipped whole (`ignoring = Some(depth)` until
/// the group closes): font/file/color/style/list/rev/rsid tables, `generator`, `info`, `pict`,
/// `object`, `themedata`, `datastore`, `fldinst`, headers/footers/footnotes, `xmlnstbl`.
const RTF_IGNORED_DESTINATIONS: &[&str] = &[
    "fonttbl",
    "filetbl",
    "colortbl",
    "stylesheet",
    "listtable",
    "listoverridetable",
    "revtbl",
    "rsidtbl",
    "generator",
    "info",
    "pict",
    "object",
    "themedata",
    "datastore",
    "fldinst",
    "header",
    "headerl",
    "headerr",
    "headerf",
    "footer",
    "footerl",
    "footerr",
    "footerf",
    "footnote",
    "xmlnstbl",
];

/// Reduce RTF to the lines of text it carries (text-stripping only, no layout).
/// CONTRACT: `\par`/`\line`/`\sect`/`\row` end a line; `\tab`/`\cell` push `\t`; `\\`/`\{`/`\}`
/// are literals; `\'hh` decodes as Windows-1252 (`cp1252_char`); `\*` and `RTF_IGNORED_DESTINATIONS`
/// skip their group; `\ucN` sets fallback count (default 1) and `\uN` resolves negative values
/// (`+ 65536`) then skips that many fallback chars (`skip_rtf_character`); `bullet`/`emdash`/
/// `endash`/quote words map to typographic chars. Source `\r`/`\n` are ignored; lines are
/// right-trimmed; trailing partial line is pushed only if non-blank.
pub(super) fn strip_rtf(source: &str) -> Vec<String> {
    let characters: Vec<char> = source.chars().collect();
    let mut lines: Vec<String> = Vec::new();
    let mut line = String::new();
    let mut index = 0usize;
    let mut depth = 0usize;
    let mut ignoring: Option<usize> = None;
    let mut unicode_skip = 1usize;

    while index < characters.len() {
        match characters[index] {
            '{' => {
                depth += 1;
                index += 1;
            }
            '}' => {
                if ignoring.map(|start| depth <= start).unwrap_or(false) {
                    ignoring = None;
                }
                depth = depth.saturating_sub(1);
                index += 1;
            }
            '\\' => {
                index += 1;
                if index >= characters.len() {
                    break;
                }

                match characters[index] {
                    '\\' | '{' | '}' => {
                        if ignoring.is_none() {
                            line.push(characters[index]);
                        }
                        index += 1;
                    }
                    '\'' => {
                        let hex: String = characters.iter().skip(index + 1).take(2).collect();
                        if let Ok(value) = u8::from_str_radix(&hex, 16) {
                            if ignoring.is_none() {
                                line.push(cp1252_char(value));
                            }
                        }
                        index += 3;
                    }
                    '*' => {
                        ignoring = Some(depth);
                        index += 1;
                    }
                    character if character.is_ascii_alphabetic() => {
                        let mut word = String::new();
                        while index < characters.len() && characters[index].is_ascii_alphabetic() {
                            word.push(characters[index]);
                            index += 1;
                        }

                        let mut negative = false;
                        let mut parameter: Option<i64> = None;
                        if index < characters.len()
                            && (characters[index] == '-' || characters[index].is_ascii_digit())
                        {
                            if characters[index] == '-' {
                                negative = true;
                                index += 1;
                            }
                            let mut digits = String::new();
                            while index < characters.len() && characters[index].is_ascii_digit() {
                                digits.push(characters[index]);
                                index += 1;
                            }
                            let value: i64 = digits.parse().unwrap_or(0);
                            parameter = Some(if negative { -value } else { value });
                        }

                        // A trailing space belongs to the control word.
                        if index < characters.len() && characters[index] == ' ' {
                            index += 1;
                        }

                        if word == "uc" {
                            unicode_skip = parameter.unwrap_or(1).max(0) as usize;
                            continue;
                        }
                        if word == "u" {
                            if ignoring.is_none() {
                                if let Some(value) = parameter {
                                    let code = if value < 0 { value + 65536 } else { value };
                                    if let Some(character) = char::from_u32(code as u32) {
                                        line.push(character);
                                    }
                                }
                            }
                            // The escape is followed by `unicode_skip` fallback chars (default 1, set
                            // by `\ucN`), which the document does not need.
                            for _ in 0..unicode_skip {
                                skip_rtf_character(&characters, &mut index);
                            }
                            continue;
                        }

                        if ignoring.is_some() {
                            continue;
                        }

                        if RTF_IGNORED_DESTINATIONS.contains(&word.as_str()) {
                            ignoring = Some(depth);
                            continue;
                        }

                        match word.as_str() {
                            "par" | "line" | "sect" => lines.push(std::mem::take(&mut line)),
                            "tab" => line.push('\t'),
                            "cell" => line.push('\t'),
                            "row" => lines.push(std::mem::take(&mut line)),
                            "bullet" => line.push('•'),
                            "emdash" => line.push('—'),
                            "endash" => line.push('–'),
                            "lquote" => line.push('‘'),
                            "rquote" => line.push('’'),
                            "ldblquote" => line.push('“'),
                            "rdblquote" => line.push('”'),
                            _ => {}
                        }
                    }
                    _ => index += 1,
                }
            }
            '\r' | '\n' => index += 1,
            character => {
                if ignoring.is_none() {
                    line.push(character);
                }
                index += 1;
            }
        }
    }

    if !line.trim().is_empty() {
        lines.push(line);
    }

    lines
        .iter()
        .map(|line| line.trim_end().to_string())
        .collect()
}

/// Advance `index` past one RTF fallback unit: one char for plain text, `\'hh` (backslash + quote +
/// 2 hex), or a whole control word (until whitespace, trailing space left for the main loop).
/// Used to skip `\uN`'s `unicode_skip` fallback characters.
fn skip_rtf_character(characters: &[char], index: &mut usize) {
    if *index >= characters.len() {
        return;
    }

    if characters[*index] != '\\' {
        *index += 1;
        return;
    }

    *index += 1;
    if *index < characters.len() && characters[*index] == '\'' {
        *index = (*index + 3).min(characters.len());
        return;
    }

    while *index < characters.len() && !characters[*index].is_whitespace() {
        *index += 1;
    }
}

// ---------------------------------------------------------------------- ANSI

pub(super) struct AnsiPalette {
    foreground: [[u8; 3]; 16],
    background: [[u8; 3]; 16],
}

/// Build the 16-colour console palette against `theme`: `foreground[i] = readable(BASE[i], page)`
/// (pulled from the page's own luminance), `background[i] = blend(page, BASE[i], 0.25)` (tinted
/// over the page). CONTRACT: index 0 foreground is always `theme.foreground`, so console black
/// stays visible on either theme.
impl AnsiPalette {
    const BASE: [[u8; 3]; 16] = [
        [12, 12, 12],
        [197, 15, 31],
        [19, 161, 14],
        [193, 156, 0],
        [0, 55, 218],
        [136, 23, 152],
        [58, 150, 221],
        [204, 204, 204],
        [118, 118, 118],
        [231, 72, 86],
        [22, 198, 12],
        [249, 241, 165],
        [59, 120, 255],
        [180, 0, 158],
        [97, 214, 214],
        [242, 242, 242],
    ];

    pub(super) fn new(theme: &LoadedTheme) -> Self {
        let page = rgb(theme.background());
        let foreground = rgb(theme.foreground());

        let mut palette = Self {
            foreground: [[0, 0, 0]; 16],
            background: [[0, 0, 0]; 16],
        };

        for index in 0..16 {
            palette.foreground[index] = readable(Self::BASE[index], page);
            palette.background[index] = blend(page, Self::BASE[index], 0.25);
        }

        // Console black is the one color that has to become the page's own text
        // color to stay visible, whichever page it is on.
        palette.foreground[0] = foreground;

        palette
    }
}

/// Split one NFO line into `Span`s on SGR escapes (`ESC [ <digits/;> m`), carrying `style` across
/// spans and flushing pending text before each `apply_sgr`. Non-`m` CSI terminators are consumed
/// without flushing or style change; a bare ESC not followed by `[` is dropped; an unterminated
/// CSI at end of line is discarded (pending text before it is still pushed).
pub(super) fn push_ansi_spans(
    spans: &mut Vec<Span>,
    line: &str,
    base: TextStyle,
    palette: &AnsiPalette,
) {
    let mut style = base;
    let mut pending = String::new();
    let mut characters = line.chars().peekable();

    while let Some(character) = characters.next() {
        if character != '\u{1B}' {
            pending.push(character);
            continue;
        }

        if characters.peek() != Some(&'[') {
            continue;
        }
        characters.next();

        let mut parameters = String::new();
        let mut terminator = None;
        for next in characters.by_ref() {
            if next.is_ascii_digit() || next == ';' {
                parameters.push(next);
            } else {
                terminator = Some(next);
                break;
            }
        }

        let flushes = terminator == Some('m');
        if flushes {
            if !pending.is_empty() {
                spans.push(Span {
                    text: std::mem::take(&mut pending),
                    style,
                });
            }
            apply_sgr(&mut style, &parameters, base, palette);
        } else if terminator.is_none() {
            // Unterminated CSI at end of line: drop the sequence; pending text is flushed below.
            break;
        }
    }

    if !pending.is_empty() {
        spans.push(Span {
            text: pending,
            style,
        });
    }
}

/// Apply SGR codes to `style`. Empty `parameters` = reset (`0`); unparsable values = `0`.
/// Supported: `0` reset foreground/background/bold/underline to `base`; `1`/`22` bold; `4`/`24`
/// underline; `7` reverse (swap foreground/background); `30..=37`/`90..=97` foreground,
/// `39` base foreground; `40..=47`/`100..=107` background, `49` none; others ignored.
fn apply_sgr(style: &mut TextStyle, parameters: &str, base: TextStyle, palette: &AnsiPalette) {
    let values: Vec<u32> = if parameters.is_empty() {
        vec![0]
    } else {
        parameters
            .split(';')
            .map(|value| value.parse().unwrap_or(0))
            .collect()
    };

    for value in values {
        match value {
            0 => {
                style.foreground = base.foreground;
                style.background = None;
                style.bold = false;
                style.underline = false;
            }
            1 => style.bold = true,
            22 => style.bold = false,
            4 => style.underline = true,
            24 => style.underline = false,
            7 => {
                let foreground = style.foreground;
                style.foreground = style.background.unwrap_or(base.foreground);
                style.background = Some(foreground);
            }
            30..=37 => style.foreground = palette.foreground[(value - 30) as usize],
            39 => style.foreground = base.foreground,
            40..=47 => style.background = Some(palette.background[(value - 40) as usize]),
            49 => style.background = None,
            90..=97 => style.foreground = palette.foreground[(value - 90 + 8) as usize],
            100..=107 => style.background = Some(palette.background[(value - 100 + 8) as usize]),
            _ => {}
        }
    }
}
