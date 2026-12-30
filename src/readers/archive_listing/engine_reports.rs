//! Parsers for external lister reports, producing the `Listing` shape of
//! `src/readers/archive_listing.rs`.
//!
//! CONTRACT: pure text parsing; no I/O, no process started. `src/engines/peazip_render.rs::list`
//! dispatches by `Backend`: SevenZip (`7z.exe l -slt --`) -> `engine_listing`; Arc (`Arc.exe v --`)
//! -> `arc_listing`; Zpaq (`zpaq.exe l`) -> `zpaq_listing`; Zstd (`zstd.exe -l`) ->
//! `zstd_listing`. `stream_listing` is the one entry consuming no report: Brotli/Bcm/Lpaq have no
//! listing command (`Backend::has_a_listing() == false`) and it synthesises the single member.

use super::{normalize_name, Listing};
use std::path::Path;

/// Separator line between 7z `l -slt` archive header and entry blocks (`----------`).
///
/// GOTCHA: `engine_listing` splits at the first occurrence; the header above also carries the
/// archive's own `Path = ...` field, so parsing only below the separator keeps it out of the
/// listing. Entries are `Key = Value` blocks separated by blank lines.
const ENGINE_SEPARATOR: &str = "----------";

/// Parse a `7z l -slt` report (`Backend::SevenZip`) into a `Listing`.
///
/// Reads only `Path`, `Size`, `Packed Size`, `Attributes` (folder `D` only), `Folder` (`+` =
/// folder) and `Encrypted` (`+`); method, CRC, timestamps, block and ratio fields are ignored.
///
/// CONTRACT: `None` when the report has no `ENGINE_SEPARATOR`, or when no entries parse (empty
/// archive or encrypted header table with nothing under the separator) — an unreadable table is
/// never reported as an empty listing.
/// CONTRACT: an entry with no `Path` but a present `Size` is a single-stream member (7z's listing
/// of `bzip2`/`zstd` etc.); it is named by `stream_member_name(archive)`. An entry with neither
/// `Path` nor `Size` is dropped.
pub(crate) fn engine_listing(report: &str, archive: &Path, file_size: u64) -> Option<Listing> {
    let (_, entries) = report.split_once(ENGINE_SEPARATOR)?;

    let mut listing = Listing::new();
    listing.file_size = file_size;

    let mut fields: Vec<(&str, &str)> = Vec::new();

    // Blank line ends an entry block; trailing "" sentinel flushes a final block when the report
    // does not end with a blank line.
    for line in entries.lines().chain(std::iter::once("")) {
        if line.trim().is_empty() {
            if !fields.is_empty() {
                push_engine_entry(&mut listing, &fields, archive);
                fields.clear();
            }
            continue;
        }

        // `Name = Value`; empty value = no answer for that field. Split on the first " = " so a
        // path containing " = " stays intact.
        if let Some((name, value)) = line.split_once(" = ") {
            fields.push((name.trim(), value.trim()));
        }
    }

    // Empty archive and unreadable table are indistinguishable here; both answer `None` (never an
    // empty `Listing`).
    if listing.entries.is_empty() {
        return None;
    }

    listing.settle_totals();
    Some(listing)
}

/// Push one entry block parsed from `fields`; dropped if it has no usable name.
fn push_engine_entry(listing: &mut Listing, fields: &[(&str, &str)], archive: &Path) {
    let value = |name: &str| {
        fields
            .iter()
            .find(|(field, _)| *field == name)
            .map(|(_, value)| *value)
    };

    let Some(name) = value("Path").map(str::to_string).or_else(|| {
        // No `Path` + present `Size` = single-stream member (`bzip2`/`zstd` via 7z); derive the
        // name from the archive file name. Absent `Size` too -> not an entry, drop.
        value("Size")?;
        stream_member_name(archive)
    }) else {
        return;
    };

    // Folder has two encodings across report shapes: `Attributes` contains `D` (7z and zip) or
    // `Folder = +` (zip); either marks a directory.
    let is_dir = value("Attributes").is_some_and(|attributes| attributes.contains('D'))
        || value("Folder") == Some("+");

    let size = value("Size")
        .and_then(|size| size.parse::<u64>().ok())
        .unwrap_or(0);
    // Empty/unparseable `Packed Size` -> `None` (e.g. a solid-block member has no per-entry packed
    // size); `Listing::settle_totals` makes `packed_total = None` if any non-dir entry is `None`.
    let packed = value("Packed Size").and_then(|packed| packed.parse::<u64>().ok());
    let encrypted = value("Encrypted") == Some("+");

    if let Some(name) = normalize_name(&name) {
        listing.push(
            name,
            if is_dir { 0 } else { size },
            packed,
            is_dir,
            encrypted,
        );
    }
}

/// Synthesise the one-member `Listing` for single-stream formats whose tool has no listing
/// command (Brotli, Bcm, Lpaq: `Backend::has_a_listing() == false`).
///
/// CONTRACT: member name = `normalize_name(stream_member_name(path))`; `size = 0`, `packed = None`
/// (`packed_total = None`), not a dir, not encrypted; `file_size` = weight on disk. `None` if
/// `path` has no usable file name.
/// WHY no size: brotli/bcm/lpaq8 streams store no uncompressed size, and decompressing to learn it
/// is not hover work.
pub(crate) fn stream_listing(path: &Path, file_size: u64) -> Option<Listing> {
    let name = normalize_name(&stream_member_name(path)?)?;

    let mut listing = Listing::new();
    listing.file_size = file_size;
    listing.push(name, 0, None, false, false);
    listing.settle_totals();

    Some(listing)
}

/// Parse `zstd -l` output (`Backend::Zstd`) for `.zst`/`.tzst`/`.zstd` into a `Listing`.
///
/// Report = header + one data line: `Frames Skips Compressed Uncompressed Ratio Check Filename`.
/// Member name = `stream_member_name(archive)` (zstd frames store no member name); `packed` =
/// Compressed column, `size` = Uncompressed column, each `number [unit]` via `stream_size`.
/// WHY this route: `zstd -l` reports uncompressed size that 7z leaves blank for `.zst`.
/// CONTRACT: data line = first line whose first two whitespace tokens both parse as `u64`
/// (Frames, Skips); header words and zstd's "not compressed by zstd" line fail that -> `None`.
pub(crate) fn zstd_listing(report: &str, archive: &Path, file_size: u64) -> Option<Listing> {
    let name = normalize_name(&stream_member_name(archive)?)?;

    // Data line = first line whose first two columns parse as `u64` counts (Frames, Skips);
    // header words and error lines fail the parse.
    let line = report.lines().find(|line| {
        let mut fields = line.split_whitespace();
        matches!((fields.next(), fields.next()),
            (Some(frames), Some(skips))
                if frames.parse::<u64>().is_ok() && skips.parse::<u64>().is_ok())
    })?;

    let mut fields = line.split_whitespace().skip(2).peekable();
    let packed = stream_size(&mut fields)?;
    // Missing/unparseable uncompressed size -> 0 (`0 B` on the page), same unknown sentinel as
    // `stream_listing`; never a fabricated size.
    let size = stream_size(&mut fields).unwrap_or(0);

    let mut listing = Listing::new();
    listing.file_size = file_size;
    listing.push(name, size, Some(packed), false, false);
    listing.settle_totals();

    Some(listing)
}

/// Parse `zpaq l` output (`Backend::Zpaq`, zpaqfranz) into a `Listing` (latest version per name).
///
/// Entry lines: `YYYY-MM-DD HH:MM:SS  [SIZE  RATIO  FLAG  NAME` — folder lines carry a `[` before
/// SIZE, ratio `dir`, flag `#`; file flag `+`; name is the rest of the line (may contain spaces).
/// Only lines passing `opens_with_a_timestamp` are entries; header/totals/closing lines skipped.
///
/// CONTRACT: name normalized; folder (`#`) size 0; `packed = None` (the ratio column is not a
/// per-entry packed byte count); not encrypted; empty result -> `None`.
pub(crate) fn zpaq_listing(report: &str, file_size: u64) -> Option<Listing> {
    let mut listing = Listing::new();
    listing.file_size = file_size;

    for line in report.lines() {
        let words = words_of(line);
        if !opens_with_a_timestamp(&words) {
            continue;
        }

        // After timestamp: size, ratio, flag, name. Folder line inserts `[` before size, shifting
        // token indices by one.
        let fields = if words.get(2).is_some_and(|(_, word)| *word == "[") {
            &words[3..]
        } else {
            &words[2..]
        };

        let (Some((_, size)), Some((_, ratio)), Some((_, flag)), Some((name_start, _))) =
            (fields.first(), fields.get(1), fields.get(2), fields.get(3))
        else {
            continue;
        };

        // Ratio must end with `%` or equal `dir`; flag must be `+` or `#`; anything else is a
        // different line shape and is skipped, not guessed at.
        let Ok(size) = size.parse::<u64>() else {
            continue;
        };
        if !(ratio.ends_with('%') || *ratio == "dir") || !matches!(*flag, "+" | "#") {
            continue;
        }

        let is_dir = *flag == "#";
        if let Some(name) = normalize_name(line[*name_start..].trim()) {
            listing.push(name, if is_dir { 0 } else { size }, None, is_dir, false);
        }
    }

    if listing.entries.is_empty() {
        return None;
    }

    listing.settle_totals();
    Some(listing)
}

/// Parse FreeArc `Arc.exe v` verbose output (`Backend::Arc`) for `.arc` into a `Listing`.
///
/// Entry lines: `DATE TIME ATTR SIZE PACKED CRC NAME...`; name is the rest of the line after CRC
/// (may contain spaces). Only timestamp-opening lines are entries; rule lines and totals skipped.
/// Folder detection: `ATTR` contains `D` (dots = file).
///
/// `packed` is deliberately not read: FreeArc's Packed column is block accounting (a later member
/// of a solid block often shows 0), so `packed = None` -> `packed_total = None`; the page shows
/// `file_size` on disk instead. Empty result -> `None`.
pub(crate) fn arc_listing(report: &str, file_size: u64) -> Option<Listing> {
    let mut listing = Listing::new();
    listing.file_size = file_size;

    for line in report.lines() {
        let words = words_of(line);
        if !opens_with_a_timestamp(&words) {
            continue;
        }

        // Columns 2..=5: attributes, size, space taken (ignored), CRC. Name starts at
        // `crc_start + crc.len()` to end of line so spaces survive.
        let (Some((_, attributes)), Some((_, size)), Some(_), Some((crc_start, crc))) =
            (words.get(2), words.get(3), words.get(4), words.get(5))
        else {
            continue;
        };

        let Ok(size) = size.parse::<u64>() else {
            continue;
        };

        let is_dir = attributes.contains('D');
        let name = line[crc_start + crc.len()..].trim();

        if let Some(name) = normalize_name(name) {
            listing.push(name, if is_dir { 0 } else { size }, None, is_dir, false);
        }
    }

    if listing.entries.is_empty() {
        return None;
    }

    listing.settle_totals();
    Some(listing)
}

/// Whitespace-split words of `line` paired with each word's start index.
/// UNIT: byte offsets into `line`; callers slice `line[start..]` for names containing spaces.
fn words_of(line: &str) -> Vec<(usize, &str)> {
    let mut words: Vec<(usize, &str)> = Vec::new();
    let mut start: Option<usize> = None;

    for (index, character) in line.char_indices() {
        if character.is_whitespace() {
            if let Some(start) = start.take() {
                words.push((start, &line[start..index]));
            }
        } else if start.is_none() {
            start = Some(index);
        }
    }

    if let Some(start) = start {
        words.push((start, &line[start..]));
    }

    words
}

/// Whether a line opens with the `YYYY-MM-DD HH:MM:SS` token pair FreeArc and zpaq put before an
/// entry. Shape check only (length + separator positions, no digit check); nothing else in either
/// report starts with this shape.
fn opens_with_a_timestamp(words: &[(usize, &str)]) -> bool {
    let (Some((_, date)), Some((_, time))) = (words.first(), words.get(1)) else {
        return false;
    };

    let at =
        |value: &str, index: usize, separator: u8| value.as_bytes().get(index) == Some(&separator);

    date.len() == 10
        && at(date, 4, b'-')
        && at(date, 7, b'-')
        && time.len() == 8
        && at(time, 2, b':')
        && at(time, 5, b':')
}

/// Read one `<number> [unit]` size from `zstd -l` fields; consumes the unit token only when
/// `unit_in_bytes` recognises it.
/// UNIT: returns bytes (`value * multiplier`, rounded to nearest `u64`).
fn stream_size<'a>(fields: &mut std::iter::Peekable<impl Iterator<Item = &'a str>>) -> Option<u64> {
    let value: f64 = fields.next()?.parse().ok()?;

    let multiplier = match fields.peek().and_then(|unit| unit_in_bytes(unit)) {
        Some(multiplier) => {
            fields.next();
            multiplier
        }
        None => 1.0,
    };

    Some((value * multiplier).round() as u64)
}

/// Bytes per `zstd -l` unit token (`B`/`KiB`/`MiB`/`GiB`/`TiB`); `None` for anything else so the
/// token is left unconsumed for the next column.
fn unit_in_bytes(unit: &str) -> Option<f64> {
    match unit {
        "B" => Some(1.0),
        "KiB" => Some(1024.0),
        "MiB" => Some(1024.0 * 1024.0),
        "GiB" => Some(1024.0 * 1024.0 * 1024.0),
        "TiB" => Some(1024.0 * 1024.0 * 1024.0 * 1024.0),
        _ => None,
    }
}

/// Derived member name for a single-stream file: file name with its last extension stripped
/// (`notes.txt.zst` -> `notes.txt`); falls back to the full name if stripping leaves an empty
/// stem; `None` only when `archive` has no UTF-8 file name.
///
/// WHY derived, not original: bzip2 and zstd streams store no member name; this matches what
/// extraction writes and is the closest true value available.
fn stream_member_name(archive: &Path) -> Option<String> {
    let name = archive.file_name().and_then(|name| name.to_str())?;

    let stem = name
        .rsplit_once('.')
        .map(|(stem, _)| stem)
        .filter(|stem| !stem.is_empty())
        .unwrap_or(name);

    Some(stem.to_string())
}
