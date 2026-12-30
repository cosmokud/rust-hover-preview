//! Pin Previous/Next walk list: folder scan cache, view-order sorting, step arithmetic.
//!
//! CONTRACT: a walk scans one folder with `std::fs::read_dir` and claims kinds via
//! `routing::kind_of_name` + `routing::readers_for` + `PreviewType::enabled_in`, not
//! `routing::kind_of` (opens `ts`/`mts` via `video_formats::matches_any_video_list`) and not
//! `is_media_file_with_facts` (`src/shell/explorer_hook/probe_trace.rs`; reads content and locks
//! `CONFIG`). GOTCHA: `kind_of_name` is not I/O-free — `claim_video`/`claim_audio` call
//! `audio_formats::probed_audio_only` (`fs::metadata` via `head::key`) and `claim_ebook` ->
//! `page_of` -> `pdf_preview::is_pdf_file_in` stats for cloud state and opens a local `.ai` for
//! `has_pdf_header`. `DirEntry::file_type`/`metadata` read cached `WIN32_FIND_DATA` with no open;
//! `facts` are read only for `SortKey::DateModified | SortKey::Size`.
//!
//! `FOLDERS` caches each folder's filtered, sorted `NavEntry` list; `NavEntry::kind` lets
//! `All`/`Category` re-filter in hand without rescanning. Capped at `FOLDER_LIMIT` (arbitrary
//! eviction; an evicted folder rescans on next walk).

use crate::app::seam::{view_sort_of, SortKey, ViewSort};
use crate::config::config::{AppConfig, PinNavFileTypes, PreviewType};
use crate::formats::routing;
use crate::paths::plain_path;
use once_cell::sync::Lazy;
use std::cmp::Ordering;
use std::collections::HashMap;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::SystemTime;

/// Folder path -> filtered, view-ordered walk entries; one scan per entry, bounded by
/// `FOLDER_LIMIT`. Lock poisoning skips cache read/write and scans uncached (`entries_for`).
static FOLDERS: Lazy<Mutex<HashMap<PathBuf, Vec<NavEntry>>>> =
    Lazy::new(|| Mutex::new(HashMap::new()));

/// Maximum cached folder scans; eviction picks an arbitrary `HashMap` key (not LRU).
///
/// UNIT: folder count.
const FOLDER_LIMIT: usize = 32;

/// One walk entry: path, its claiming `PreviewType`, and `Facts` only when the view sort is
/// `SortKey::DateModified` or `SortKey::Size`.
///
/// INVARIANT: name and type orders leave `facts` as `None` (no metadata read at all).
#[derive(Clone)]
struct NavEntry {
    path: PathBuf,
    kind: PreviewType,
    facts: Option<Facts>,
}

/// Walk list for `current`: files in `current`'s folder in display order, filtered by `walks`.
/// Returns `None` only when `current` has no parent folder.
///
/// CONTRACT: unreadable/empty folder -> `Some(vec![])`. A file no kind claims gives
/// `wanted = None`, which `nav_mode_for` maps to `pin_nav_others` (so `All` still returns the
/// folder's entries). `anchor` overrides the category derived from `current` via
/// `wanted_category`.
///
/// ORDER: `entries_for(folder, config)` (cached scan ordered by `view_sort_of(folder)` or
/// natural name order) -> `nav_mode_for(wanted, config, band_open)` -> `walks` filter. One
/// scan feeds both `All` and `Category` because `NavEntry::kind` is kept.
///
/// `band_open`: pinned sound's playlist band is open, forcing its walk to `Category`
/// regardless of `pin_nav_audio` (see `nav_mode_for`).
pub fn list_for(
    current: &Path,
    anchor: Option<routing::NavCategory>,
    config: &AppConfig,
    band_open: bool,
) -> Option<Vec<PathBuf>> {
    let folder = current.parent()?;

    let entries = entries_for(folder, config)?;

    // WHY anchor is carried: recomputing from `current` collapsed a PDF-anchored walk to
    // sounds-only after stepping onto an MP3. `None` anchors on `current` (first press / no
    // session behind the walk; resolved in `answer_pin_job`).
    let wanted = anchor.or_else(|| wanted_category(current, config));
    let mode = nav_mode_for(wanted, config, band_open);

    Some(
        entries
            .iter()
            .filter(|entry| walks(entry.kind, wanted, mode))
            .map(|entry| entry.path.clone())
            .collect(),
    )
}

/// `NavCategory` the walk anchored on `current` is narrowed to, or `None` when no kind claims it.
///
/// Uses `routing::kind_of` (`Asked::File`; may read content: `ts`/`mts` probe, `.ai` header,
/// model/DXF claims), so never call under the `CONFIG` lock. `answer_pin_job` resolves it only
/// when `anchor` is `None` and carries it in `PinStep::anchor` for later presses.
pub(crate) fn wanted_category(current: &Path, config: &AppConfig) -> Option<routing::NavCategory> {
    routing::kind_of(current, config).map(routing::nav_category)
}

/// `PinNavFileTypes` switch for a walk anchored on `wanted`.
///
/// ORDER: `Images -> pin_nav_image`, `Video -> pin_nav_video`, `Audio` with `band_open ->
/// Category`, `Audio -> pin_nav_audio`, everything else (including `None`) -> `pin_nav_others`.
///
/// GOTCHA: `band_open` (pinned sound's playlist band up) forces `Category` without writing
/// `pin_nav_audio`, so the tray keeps the user's choice and the walk reverts when the band
/// closes. Other categories ignore `band_open`.
pub fn nav_mode_for(
    wanted: Option<routing::NavCategory>,
    config: &AppConfig,
    band_open: bool,
) -> PinNavFileTypes {
    match wanted {
        Some(routing::NavCategory::Images) => config.pin_nav_image,
        Some(routing::NavCategory::Video) => config.pin_nav_video,
        Some(routing::NavCategory::Audio) if band_open => PinNavFileTypes::Category,
        Some(routing::NavCategory::Audio) => config.pin_nav_audio,
        _ => config.pin_nav_others,
    }
}

/// Whether an entry of `kind` is on the walk: always under `All`; under `Category` only when
/// `wanted` is `Some` and equals `routing::nav_category(kind)` (`None` matches nothing).
fn walks(kind: PreviewType, wanted: Option<routing::NavCategory>, mode: PinNavFileTypes) -> bool {
    mode == PinNavFileTypes::All
        || (wanted.is_some() && wanted == Some(routing::nav_category(kind)))
}

/// File one `step` from `current` in `list`, wrapping at both ends; `None` when `list` is empty.
///
/// CONTRACT (matching via `same_file`):
/// - `current` in list: index `(index + step).rem_euclid(len)`; both ends wrap; `step == 0`
///   returns `current`.
/// - `current` not in list (e.g. `Category` narrowed it out): `step >= 0` -> `list.first()`,
///   `step < 0` -> `list.last()`; the pinned file itself is left untouched.
pub fn step_to(current: &Path, list: &[PathBuf], step: i32) -> Option<PathBuf> {
    if list.is_empty() {
        return None;
    }

    let Some(position) = list.iter().position(|entry| same_file(entry, current)) else {
        return if step >= 0 {
            list.first().cloned()
        } else {
            list.last().cloned()
        };
    };

    let last = list.len() as i32 - 1;
    let from = position as i32;
    // UNIT: `step` is signed list positions; `rem_euclid` wraps negatives and leaves 0 on `from`.
    let next = (from + step).rem_euclid(last + 1);
    list.get(next as usize).cloned()
}

/// Drop the cached scan of `folder`; the next walk rescans so additions, moves and deletions
/// are reflected.
///
/// Caller: `src/ui/preview_window/pin_walk.rs::answer_pin_job` before each walk read (it
/// reconciles the carried playlist against the fresh list on every step).
pub(crate) fn forget_folder(folder: &Path) {
    if let Ok(mut folders) = FOLDERS.lock() {
        folders.remove(folder);
    }
}

/// Clear and shrink the folder scan cache.
///
/// Callers: `pin_lifecycle::end_pin_beside_the_state` on every pin end, and
/// `preview_window::clear_idle_caches` (away/idle flush via `app::away_flush::flush_the_caches`
/// or `requests::trim_caches`, only when `nothing_is_on_screen_here`).
pub(crate) fn clear_folders() {
    if let Ok(mut folders) = FOLDERS.lock() {
        folders.clear();
        folders.shrink_to_fit();
    }
}

/// Cached filtered/ordered entries for `folder`; scans on a miss and caches the result.
///
/// ORDER: reads `view_sort_of(folder)` before `scan`, so the list follows the view's displayed
/// sort and not name order alone. On a miss with `FOLDERS.len() >= FOLDER_LIMIT`, evicts an
/// arbitrary key before inserting. Poisoned `FOLDERS` lock returns the freshly scanned list
/// uncached.
///
/// GOTCHA: production reaches this only through `answer_pin_job`, which calls `forget_folder`
/// first, so every production walk rescans; the cache serves repeated `list_for` calls that do
/// not forget.
fn entries_for(folder: &Path, config: &AppConfig) -> Option<Vec<NavEntry>> {
    if let Ok(folders) = FOLDERS.lock() {
        if let Some(cached) = folders.get(folder) {
            return Some(cached.clone());
        }
    }

    let sort = view_sort_of(folder);
    let entries = scan(folder, config, sort);
    let ordered = {
        let mut entries = entries;
        order(&mut entries, sort);
        entries
    };

    let Ok(mut folders) = FOLDERS.lock() else {
        return Some(ordered);
    };

    if folders.len() >= FOLDER_LIMIT {
        // Evict an arbitrary key (`HashMap` order), not LRU: a scan is a name list and the
        // evicted folder simply rescans on its next walk.
        if let Some(dropped) = folders.keys().next().cloned() {
            folders.remove(&dropped);
        }
    }
    folders.insert(folder.to_path_buf(), ordered.clone());

    Some(ordered)
}

/// Scan `folder` into unsorted walk entries (`kind_of_name` claim, enabled gate, reader
/// availability, optional metadata for date/size orders). Unreadable folder -> empty vec.
///
/// WHY `installed` cache: `routing::readers_for` probes installed readers/engines per kind
/// (`office_formats::app_installed`, LibreOffice, ImageMagick, PeaZip, Calibre, WebView2, f3d,
/// ffmpeg); asking per file would repeat registry/install checks across the folder, so the
/// answer is cached per `PreviewType` for the scan.
fn scan(folder: &Path, config: &AppConfig, sort: Option<ViewSort>) -> Vec<NavEntry> {
    let Ok(read) = std::fs::read_dir(folder) else {
        return Vec::new();
    };

    // Metadata needed only for date/size columns; name and type come from the name alone.
    let needs_metadata = matches!(
        sort.map(|sort| sort.key),
        Some(SortKey::DateModified | SortKey::Size)
    );

    let mut installed: HashMap<PreviewType, bool> = HashMap::new();
    let mut entries: Vec<NavEntry> = Vec::new();

    for entry in read.flatten() {
        // `file_type` reads cached `WIN32_FIND_DATA` attributes (no open); `is_file` skips
        // directories and name-surrogate reparse points (symlinks/junctions). Cloud placeholders
        // still pass `is_file`, but nothing here opens them.
        // XREF: `src/engines/document_cache.rs::FolderIndex::of` uses the same filter.
        if !entry.file_type().is_ok_and(|kind| kind.is_file()) {
            continue;
        }

        let path = entry.path();

        // Name gates kind; kind gates everything else. A name no list claims ends the walk.
        //
        // WHY `routing::kind_of_name` (`Asked::Name`): this is the only folder-wide walk, and
        // `routing::kind_of` opens `ts`/`mts` to tell MPEG-TS from TypeScript
        // (`video_formats::matches_any_video_list`) — a content read per candidate, and a cloud
        // download on a placeholder folder.
        //
        // GOTCHA: `Asked::Name` claims `ts`/`mts` as `Videos` by list membership
        // (`video_formats::claims_any_video_name`), so a TypeScript `.ts` file is walked as a
        // video while a hover's `kind_of` calls it `Text`; `claim_video`/`claim_audio` also call
        // `audio_formats::probed_audio_only(path)` (`head::key` -> `fs::metadata`) even under
        // `Asked::Name`. The mismatch is accepted to keep the scan free of `File::open`.
        let Some(kind) = routing::kind_of_name(&path, config) else {
            continue;
        };

        // Tray-switched-off kind is not walked. Asked per entry, not cached: the gate is a
        // field read and can change between steps of the same pin.
        if !kind.enabled_in(config) {
            continue;
        }

        // Reader availability cached per kind for this scan: `readers_for` narrows the kind's
        // chain to installed readers (`office_formats::app_installed`, engine availability and
        // per-file refusal marks). GOTCHA: keyed by `PreviewType`, not path, so the first entry
        // of a kind fixes the answer for the rest of the scan.
        let can_read = match installed.get(&kind) {
            Some(known) => *known,
            None => {
                let can_read = !routing::readers_for(kind, &path, config).is_empty();
                installed.insert(kind, can_read);
                can_read
            }
        };
        if !can_read {
            continue;
        }

        // Metadata only when the order needs it; `DirEntry::metadata` uses cached find data
        // (no open, no cloud hydration). Failure leaves `facts: None`.
        if needs_metadata {
            if let Ok(metadata) = entry.metadata() {
                entries.push(NavEntry {
                    path,
                    kind,
                    facts: Some(Facts {
                        modified: metadata.modified().ok(),
                        bytes: metadata.len(),
                    }),
                });
                continue;
            }
        }

        entries.push(NavEntry {
            path,
            kind,
            facts: None,
        });
    }

    entries
}

/// `NavEntry::facts` payload for date/size sorts: mtime (`None` when unreadable) and byte length.
#[derive(Clone)]
struct Facts {
    modified: Option<SystemTime>,
    bytes: u64,
}

/// Sort walk entries in the listing's view order (`sort`), or natural name order when `None`.
///
/// CONTRACT: the column direction applies to the key only; ties (and the name after every
/// other column) always use ascending `natural_cmp`. Missing `Facts`/mtime sort as `None`
/// before `Some` (`Option` `Ord`): first ascending, last descending.
fn order(entries: &mut [NavEntry], sort: Option<ViewSort>) {
    let key = sort.map(|sort| sort.key).unwrap_or(SortKey::Name);
    let descending = sort.map(|sort| sort.descending).unwrap_or(false);

    entries.sort_by(|a, b| {
        // Direction applies to the column key only (below); the name tie-break stays
        // ascending, so equal dates/sizes keep name order in both directions.
        let by_key = match key {
            // Name is the key here, so it takes the direction; the name tie-break is a no-op.
            SortKey::Name => natural_cmp(&a.path, &b.path),
            SortKey::DateModified => {
                // `Option` ordering puts `None` (unreadable/missing mtime) before `Some`:
                // first ascending, last descending.
                let left = a.facts.as_ref().and_then(|facts| facts.modified);
                let right = b.facts.as_ref().and_then(|facts| facts.modified);
                left.cmp(&right)
            }
            SortKey::Size => {
                let left = a.facts.as_ref().map(|facts| facts.bytes);
                let right = b.facts.as_ref().map(|facts| facts.bytes);
                left.cmp(&right)
            }
            SortKey::FileType => {
                // Groups by `kind_rank` (`CLAIMS` order); `natural_cmp` below breaks ties
                // within a kind. Approximates Explorer's Type column without a registry lookup.
                kind_rank(a.kind).cmp(&kind_rank(b.kind))
            }
        };

        // Reverse the column key before the name tie-break (never the combined tuple) so
        // equal values keep ascending name order in a descending column.
        let by_key = if descending { by_key.reverse() } else { by_key };

        by_key.then_with(|| natural_cmp(&a.path, &b.path))
    });
}

/// `FileType` sort rank for `kind`, matching `CLAIMS` order in `src/formats/routing.rs`:
/// `Videos`=0, `Audio`=1, `Ebook`=2, `Archives`=3, `Peazip`=4, `Calibre`=5, `Document`=6,
/// `Libre`=7, `Magick`=8, `Design`=9, `Vector`=10, `Text`=11, `Fonts`=12, `Models`=13,
/// `Images`=14.
///
/// WHY hand-written: `PreviewType` does not derive `Ord` (`src/config/config/setting_types.rs`);
/// exhaustive match forces a new kind to choose a rank.
fn kind_rank(kind: PreviewType) -> u8 {
    match kind {
        PreviewType::Videos => 0,
        PreviewType::Audio => 1,
        PreviewType::Ebook => 2,
        PreviewType::Archives => 3,
        PreviewType::Peazip => 4,
        PreviewType::Calibre => 5,
        PreviewType::Document => 6,
        PreviewType::Libre => 7,
        PreviewType::Magick => 8,
        PreviewType::Design => 9,
        PreviewType::Vector => 10,
        PreviewType::Text => 11,
        PreviewType::Fonts => 12,
        PreviewType::Models => 13,
        PreviewType::Images => 14,
    }
}

/// Natural name order over `file_name()` (missing/non-UTF-8 name compares as `""`), matching
/// Explorer's `Name` column ordering for ASCII names.
///
/// CONTRACT: compares left to right; when both sides start with ASCII digits, the whole digit
/// runs compare numerically (leading zeros trimmed, so `img007 == img7`); otherwise one char
/// at a time, lowercased (`to_ascii_lowercase`) first and exact ASCII as tie-break (uppercase
/// before lowercase, so `README.md < readme.txt`). All-digit names sort numerically.
///
/// WHY hand-written: `shlwapi::StrCmpLogicalW` would be a new dependency/FFI call with no other
/// use in this build; this is small and unit-testable. Callers: `order`, `pin_playlist`.
pub(super) fn natural_cmp(a: &Path, b: &Path) -> Ordering {
    let left = a
        .file_name()
        .and_then(|name| name.to_str())
        .unwrap_or_default();
    let right = b
        .file_name()
        .and_then(|name| name.to_str())
        .unwrap_or_default();

    natural_str_cmp(left, right)
}

/// `natural_cmp` over names, so tests need no paths.
fn natural_str_cmp(a: &str, b: &str) -> Ordering {
    let mut left = a.chars().peekable();
    let mut right = b.chars().peekable();

    loop {
        match (left.peek().copied(), right.peek().copied()) {
            (None, None) => return Ordering::Equal,
            (None, Some(_)) => return Ordering::Less,
            (Some(_), None) => return Ordering::Greater,
            (Some(l), Some(r)) => {
                let left_digits = l.is_ascii_digit();
                let right_digits = r.is_ascii_digit();

                if left_digits && right_digits {
                    let left_run = take_digits(&mut left);
                    let right_run = take_digits(&mut right);
                    // Trim leading zeros so `007` and `7` compare equal as numbers.
                    let left_number = left_run.trim_start_matches('0');
                    let right_number = right_run.trim_start_matches('0');

                    match left_number
                        .len()
                        .cmp(&right_number.len())
                        .then_with(|| left_number.cmp(right_number))
                    {
                        Ordering::Equal => continue,
                        other => return other,
                    }
                } else {
                    // Not both digits: compare ASCII-lowercased first, exact chars as tie-break
                    // (uppercase before lowercase, so `README` < `readme`).
                    let ordering = l
                        .to_ascii_lowercase()
                        .cmp(&r.to_ascii_lowercase())
                        .then_with(|| l.cmp(&r));
                    match ordering {
                        Ordering::Equal => {
                            left.next();
                            right.next();
                        }
                        other => return other,
                    }
                }
            }
        }
    }
}

/// Consume and return the leading ASCII digit run of `chars` (leading zeros preserved).
fn take_digits(chars: &mut std::iter::Peekable<std::str::Chars<'_>>) -> String {
    let mut run = String::new();
    while let Some(c) = chars.peek().copied() {
        if !c.is_ascii_digit() {
            break;
        }
        run.push(c);
        chars.next();
    }
    run
}

/// Walk identity of two paths: exact equality, or equal after `paths::plain_path` with ASCII
/// case-insensitive compare (so verbatim `\\?\` and plain spellings match).
///
/// WHY: the Shell returns verbatim paths while scan results are plain; a mismatch sends the
/// first `Next` to the top of the folder instead of the file beside the pinned one.
pub(crate) fn same_file(a: &Path, b: &Path) -> bool {
    a == b || plain_path(a).eq_ignore_ascii_case(&plain_path(b))
}

/// Whether two file paths are in the same folder: `same_file`-style comparison of their
/// parents (`plain_path`, ASCII case-insensitive); `(None, None) -> true` (two bare names),
/// one `None` -> false.
///
/// WHY: keeps a listing pick in the existing playlist instead of starting another.
pub(crate) fn same_folder(a: &Path, b: &Path) -> bool {
    match (a.parent(), b.parent()) {
        (Some(x), Some(y)) => plain_path(x).eq_ignore_ascii_case(&plain_path(y)),
        (None, None) => true,
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::config::config::{
        DEFAULT_PIN_NAV_AUDIO, DEFAULT_PIN_NAV_IMAGE, DEFAULT_PIN_NAV_OTHERS, DEFAULT_PIN_NAV_VIDEO,
    };

    /// Fresh test folder under the temp dir, named by the test and cleared first.
    fn folder_named(name: &str) -> PathBuf {
        let folder = std::env::temp_dir()
            .join("rust-hover-preview-pin-navigation-tests")
            .join(name);
        let _ = std::fs::remove_dir_all(&folder);
        std::fs::create_dir_all(&folder).expect("a folder a test can write to");
        folder
    }

    /// Write a zero-filled file of `bytes` bytes and return its path; size is the only file
    /// property a test sets without filesystem timestamps.
    fn file_of(folder: &Path, name: &str, bytes: usize) -> PathBuf {
        let path = folder.join(name);
        std::fs::write(&path, vec![0u8; bytes]).expect("a file a test can write");
        path
    }

    /// File-name strings of `list`, in order.
    fn names(list: &[PathBuf]) -> Vec<String> {
        list.iter()
            .map(|path| {
                path.file_name()
                    .map(|name| name.to_string_lossy().into_owned())
                    .unwrap_or_default()
            })
            .collect()
    }

    /// Walk `folder` with no view sort (`walked_in` with `None`); empties `FOLDERS` first.
    fn walked(folder: &Path, current: &Path, mode: PinNavFileTypes) -> Vec<String> {
        walked_in(folder, current, None, mode)
    }

    /// Walk `folder` with optional `ViewSort`; clears `FOLDERS` and applies the production
    /// `walks` filter.
    fn walked_in(
        folder: &Path,
        current: &Path,
        sort: Option<ViewSort>,
        mode: PinNavFileTypes,
    ) -> Vec<String> {
        FOLDERS.lock().expect("the walk's own map").clear();

        let config = AppConfig {
            pin_nav_image: mode,
            pin_nav_video: mode,
            pin_nav_audio: mode,
            pin_nav_others: mode,
            ..AppConfig::default()
        };

        let entries = scan(folder, &config, sort);
        let mut ordered = entries;
        order(&mut ordered, sort);

        // Same filter production applies (cannot pass while production differs).
        let wanted = wanted_category(current, &config);
        let mode = nav_mode_for(wanted, &config, false);
        let walked: Vec<PathBuf> = ordered
            .iter()
            .filter(|entry| walks(entry.kind, wanted, mode))
            .map(|entry| entry.path.clone())
            .collect();

        names(&walked)
    }

    /// Hand-built `NavEntry`: path name, kind, size, and mtime `days_ago` days after UNIX_EPOCH.
    fn entry(name: &str, kind: PreviewType, bytes: u64, days_ago: u64) -> NavEntry {
        NavEntry {
            path: PathBuf::from(name),
            kind,
            facts: Some(Facts {
                modified: Some(
                    SystemTime::UNIX_EPOCH + std::time::Duration::from_secs(86_400 * days_ago),
                ),
                bytes,
            }),
        }
    }

    /// Names of `entries` after `order(_, sort)`.
    fn ordered(entries: Vec<NavEntry>, sort: Option<ViewSort>) -> Vec<String> {
        let mut entries = entries;
        order(&mut entries, sort);
        names(
            &entries
                .iter()
                .map(|entry| entry.path.clone())
                .collect::<Vec<PathBuf>>(),
        )
    }

    /// `natural_str_cmp`: digit runs numeric, leading zeros equal, case-insensitive first
    /// with uppercase-before-lowercase tie-break, shorter prefix first.
    #[test]
    fn a_walk_orders_numbers_the_way_a_hand_reads_them() {
        assert_eq!(natural_str_cmp("img2.png", "img10.png"), Ordering::Less);
        assert_eq!(natural_str_cmp("img10.png", "img2.png"), Ordering::Greater);
        assert_eq!(natural_str_cmp("img2.png", "img2.png"), Ordering::Equal);

        assert_eq!(natural_str_cmp("part 3.txt", "part 10.txt"), Ordering::Less);
        assert_eq!(natural_str_cmp("2.txt", "10.txt"), Ordering::Less);
        assert_eq!(natural_str_cmp("img007.png", "img7.png"), Ordering::Equal);
        assert_eq!(natural_str_cmp("a1b2.png", "a1b10.png"), Ordering::Less);

        // Case-insensitive first: `README` sits next to `readme`, uppercase first.
        assert_eq!(natural_str_cmp("README.md", "readme.txt"), Ordering::Less);
        assert_eq!(
            natural_str_cmp("notes.txt", "notes.txt.bak"),
            Ordering::Less
        );
    }

    /// Walk order is natural (`img1, img2, img10`), unlike byte order (`img1, img10, img2`).
    #[test]
    fn a_folder_of_numbered_names_is_walked_in_the_order_they_are_read_in() {
        let folder = folder_named("numbered");
        file_of(&folder, "img10.png", 10);
        file_of(&folder, "img2.png", 10);
        file_of(&folder, "img1.png", 10);

        let walked = walked(&folder, &folder.join("img1.png"), PinNavFileTypes::All);
        assert_eq!(walked, vec!["img1.png", "img2.png", "img10.png"]);

        let mut by_byte = vec![
            PathBuf::from("img1.png"),
            PathBuf::from("img2.png"),
            PathBuf::from("img10.png"),
        ];
        by_byte.sort();
        assert_eq!(
            names(&by_byte),
            vec!["img1.png", "img10.png", "img2.png"],
            "which is the order a plain comparison gives, and the one a walk must not have"
        );
    }

    /// All four `SortKey` columns reproduce ascending and descending order; `entry` sets
    /// dates by hand because filesystem timestamps cannot be set here.
    #[test]
    fn every_column_a_listing_is_sorted_by_is_reproduced_both_ways_round() {
        // Fixture chosen so each column gives a distinct order.
        let entries = || {
            vec![
                entry("clip.mp4", PreviewType::Videos, 300, 30),
                entry("note.txt", PreviewType::Text, 100, 10),
                entry("shot.png", PreviewType::Images, 200, 20),
                entry("atlas.pdf", PreviewType::Ebook, 400, 40),
            ]
        };

        for (key, ascending) in [
            (
                SortKey::Name,
                vec!["atlas.pdf", "clip.mp4", "note.txt", "shot.png"],
            ),
            // `days_ago` 1..4: ascending date is youngest first; differs from size order.
            (
                SortKey::DateModified,
                vec!["note.txt", "shot.png", "clip.mp4", "atlas.pdf"],
            ),
            (
                SortKey::Size,
                vec!["note.txt", "shot.png", "clip.mp4", "atlas.pdf"],
            ),
            // `kind_rank` order: Videos, Ebook, Text, Images (see `kind_rank`).
            (
                SortKey::FileType,
                vec!["clip.mp4", "atlas.pdf", "note.txt", "shot.png"],
            ),
        ] {
            let up = ordered(
                entries(),
                Some(ViewSort {
                    key,
                    descending: false,
                }),
            );
            let down = ordered(
                entries(),
                Some(ViewSort {
                    key,
                    descending: true,
                }),
            );

            assert_eq!(up, ascending, "{key:?} ascending");

            // Distinct column values -> descending is the exact reverse of ascending.
            let mut reversed = up.clone();
            reversed.reverse();
            assert_eq!(
                down, reversed,
                "{key:?} descending, which is the ascending walk the other way round"
            );
        }

        // Tie-break is always ascending name order: equal sizes stay `a.png, b.png` in both
        // directions (reversing the whole comparator would give `b.png, a.png` descending).
        let tied = vec![
            entry("b.png", PreviewType::Images, 10, 1),
            entry("a.png", PreviewType::Images, 10, 1),
        ];
        assert_eq!(
            ordered(
                tied.clone(),
                Some(ViewSort {
                    key: SortKey::Size,
                    descending: false
                })
            ),
            vec!["a.png", "b.png"],
            "equal sizes fall to the name, the way round it is read"
        );
        assert_eq!(
            ordered(
                tied,
                Some(ViewSort {
                    key: SortKey::Size,
                    descending: true
                })
            ),
            vec!["a.png", "b.png"],
            "and a descending column does not turn the names about under them"
        );
    }

    /// `view_sort_of` yields `None` (no column, dragged items, search, unhovered folder):
    /// `walked` and `order(_, None)` both fall back to natural name order.
    #[test]
    fn a_listing_with_no_order_to_copy_is_walked_in_name_order() {
        let folder = folder_named("no-order");
        file_of(&folder, "img10.png", 10);
        file_of(&folder, "img2.png", 20);
        file_of(&folder, "img1.png", 30);

        // No cached sort (icon view, moved items, search, never hovered).
        assert_eq!(
            walked(&folder, &folder.join("img1.png"), PinNavFileTypes::All),
            vec!["img1.png", "img2.png", "img10.png"]
        );

        // Same names through `order` with `sort = None`.
        assert_eq!(
            ordered(
                vec![
                    entry("img10.png", PreviewType::Images, 10, 1),
                    entry("img2.png", PreviewType::Images, 20, 2),
                    entry("img1.png", PreviewType::Images, 30, 3),
                ],
                None
            ),
            vec!["img1.png", "img2.png", "img10.png"],
            "no sort at all is the name order, which is what a default view shows"
        );
    }

    /// `All` includes every readable kind; `Category` keeps only `nav_category(kind) == wanted`
    /// (`Category` on an audio anchor keeps `.mp3`, drops `.mp4`/`.txt`).
    #[test]
    fn the_two_answers_narrow_the_same_walk_by_different_rules() {
        let folder = folder_named("two-answers");
        file_of(&folder, "a.mp4", 10);
        let song = file_of(&folder, "b.mp3", 10);
        file_of(&folder, "c.mp3", 10);
        file_of(&folder, "d.txt", 10);

        let film = folder.join("a.mp4");
        assert_eq!(
            walked(&folder, &film, PinNavFileTypes::All),
            vec!["a.mp4", "b.mp3", "c.mp3", "d.txt"],
            "`All` walks a folder end to end, so a video sits beside a sound"
        );

        assert_eq!(
            walked(&folder, &song, PinNavFileTypes::Category),
            vec!["b.mp3", "c.mp3"],
            "`Category` walks only what is the same kind of thing, which for a sound is the \
             sounds"
        );
    }

    /// Image anchor reads `pin_nav_image`: `All` includes all kinds; `Category` keeps
    /// `.png`/`.jpg` only.
    #[test]
    fn a_walk_anchored_on_a_picture_reads_the_image_switch() {
        let folder = folder_named("picture-anchor");
        let photo = file_of(&folder, "a.png", 10);
        file_of(&folder, "b.mp3", 10);
        file_of(&folder, "c.txt", 10);
        file_of(&folder, "d.jpg", 10);

        assert_eq!(
            walked(&folder, &photo, PinNavFileTypes::All),
            vec!["a.png", "b.mp3", "c.txt", "d.jpg"],
            "`All` walks the folder end to end, so a photo sits beside a sound"
        );

        assert_eq!(
            walked(&folder, &photo, PinNavFileTypes::Category),
            vec!["a.png", "d.jpg"],
            "`Category` walks the pictures, and `.jpg` is a picture the same way `.png` is"
        );
    }

    /// Audio anchor with band open forces `Category` without mutating `config.pin_nav_audio`;
    /// with band closed the user's `All` applies.
    #[test]
    fn a_sound_band_walks_the_folders_sounds_whatever_the_audio_switch_says() {
        let folder = folder_named("band-open");
        let song = file_of(&folder, "a.mp3", 10);
        file_of(&folder, "b.txt", 10);
        file_of(&folder, "c.mp3", 10);

        FOLDERS.lock().expect("the walk's own map").clear();

        let config = AppConfig {
            pin_nav_audio: PinNavFileTypes::All,
            ..Default::default()
        };
        let wanted = wanted_category(&song, &config);

        assert_eq!(
            nav_mode_for(wanted, &config, true),
            PinNavFileTypes::Category,
            "a band that is up lists sounds, so the walk behind it is the folder's sounds"
        );
        assert_eq!(
            list_for(&song, None, &config, true).map(|list| names(&list)),
            Some(vec!["a.mp3".to_string(), "c.mp3".to_string()]),
            "and a document beside them is not in it"
        );

        assert_eq!(
            nav_mode_for(wanted, &config, false),
            PinNavFileTypes::All,
            "a band that is down is the walk the user's own switch asks for"
        );
        assert_eq!(
            list_for(&song, None, &config, false).map(|list| names(&list)),
            Some(vec![
                "a.mp3".to_string(),
                "b.txt".to_string(),
                "c.mp3".to_string()
            ]),
            "which is every file of the folder here"
        );

        assert_eq!(
            config.pin_nav_audio,
            PinNavFileTypes::All,
            "and the switch is never written: the tray keeps showing what the user chose"
        );
    }

    /// `audio_preview_enabled = false` removes `.mp3` from the walk; `.txt` remains.
    #[test]
    fn a_kind_the_tray_has_switched_off_is_not_stepped_onto() {
        let folder = folder_named("switched-off");
        file_of(&folder, "a.txt", 10);
        file_of(&folder, "b.mp3", 10);

        FOLDERS.lock().expect("the walk's own map").clear();

        let config = AppConfig {
            audio_preview_enabled: false,
            ..Default::default()
        };
        let current = folder.join("a.txt");

        let list = list_for(&current, None, &config, false)
            .map(|list| names(&list))
            .unwrap_or_default();
        assert_eq!(list, vec!["a.txt"], "a switched-off kind is not a step");
    }

    /// A kind with no installed reader is excluded (`.epub` needs Calibre); `.psd` (native
    /// reader) and `.png` stay. `.epub` inclusion equals `!readers_for(Calibre).is_empty()`.
    #[test]
    fn a_file_nothing_on_this_machine_can_be_drawn_with_is_not_stepped_onto() {
        let folder = folder_named("no-reader");
        file_of(&folder, "a.txt", 10);
        file_of(&folder, "b.psd", 10);
        let book = file_of(&folder, "c.epub", 10);
        file_of(&folder, "d.png", 10);

        let list = walked(&folder, &folder.join("a.txt"), PinNavFileTypes::All);

        assert!(
            list.contains(&"b.psd".to_string()),
            "a design document keeps a picture of itself, so it needs no engine: {list:?}"
        );
        assert!(list.contains(&"d.png".to_string()));

        // Assert the rule (inclusion == Calibre reader available), not the machine-specific answer.
        assert_eq!(
            list.contains(&"c.epub".to_string()),
            !routing::readers_for(PreviewType::Calibre, &book, &AppConfig::default()).is_empty(),
            "a book is a step exactly when an engine on this machine can convert it"
        );

        // Only stat/cached metadata here (no `File::open`); the `.epub` file itself is untouched.
        assert!(book.exists());
    }

    /// `step_to` wraps at both ends: `+1` past last -> first, `-1` before first -> last,
    /// `step 0` stays, empty list -> `None`.
    #[test]
    fn a_folder_is_walked_round_and_both_ends_come_back_to_the_other() {
        let folder = folder_named("wrap");
        file_of(&folder, "a.txt", 10);
        let b = file_of(&folder, "b.txt", 10);
        let c = file_of(&folder, "c.txt", 10);
        let a = folder.join("a.txt");

        let list = walked(&folder, &b, PinNavFileTypes::All)
            .into_iter()
            .map(|name| folder.join(name))
            .collect::<Vec<PathBuf>>();

        assert_eq!(step_to(&b, &list, 1).as_deref(), Some(c.as_path()));
        assert_eq!(
            step_to(&c, &list, 1).as_deref(),
            Some(a.as_path()),
            "past the last file is the first"
        );
        assert_eq!(
            step_to(&a, &list, -1).as_deref(),
            Some(c.as_path()),
            "and before the first is the last"
        );
        assert_eq!(step_to(&b, &list, 0).as_deref(), Some(b.as_path()));
        assert_eq!(step_to(&b, &[], 1), None, "an empty walk steps nowhere");
    }

    /// A `current` not in `list` has no position: `step_to(_, +1)` -> first, `step_to(_, -1)` ->
    /// last; the file itself is untouched. Reachable when its kind was switched off after pin-up.
    #[test]
    fn a_file_the_walk_does_not_have_steps_on_from_the_end_it_points_at() {
        let folder = folder_named("off-list");
        let a = file_of(&folder, "a.mp3", 10);
        let b = file_of(&folder, "b.mp3", 10);
        let c = file_of(&folder, "c.mp3", 10);
        // `d.cdr` is a previewable kind with no reader here; the hand-built `list` omits it to
        // exercise `step_to`'s off-list branch without scanning.
        let unreadable = file_of(&folder, "d.cdr", 10);

        let list = vec![a.clone(), b.clone(), c.clone()];

        assert!(
            !list.contains(&folder.join("d.cdr")),
            "the file the pin is on is a kind nothing on this machine can draw"
        );
        assert_eq!(
            step_to(&unreadable, &list, 1).as_deref(),
            Some(a.as_path()),
            "`Next` from off the list is the first file"
        );
        assert_eq!(
            step_to(&unreadable, &list, -1).as_deref(),
            Some(c.as_path()),
            "and `Previous` from off the list is the last"
        );
        assert!(
            unreadable.exists(),
            "and the file pinned is still there to be pinned back to"
        );
    }

    /// `same_file` treats plain and verbatim (`\\?\`, `\\?\UNC\`) spellings as one file,
    /// so `step_to` finds the list entry instead of falling to the folder's end.
    #[test]
    fn a_verbatim_path_is_the_same_file_as_the_plain_spelling_of_it() {
        let plain = Path::new(r"C:\art\clip.mp4");
        let verbatim = Path::new(r"\\?\C:\art\clip.mp4");
        assert!(same_file(plain, verbatim));
        assert!(same_file(verbatim, plain));
        assert!(!same_file(plain, Path::new(r"C:\art\other.mp4")));

        assert!(same_file(
            Path::new(r"\\?\UNC\server\share\clip.mp4"),
            Path::new(r"\\server\share\clip.mp4")
        ));

        // Production shape: Shell-supplied verbatim pin path stepping through plain scan paths.
        let list = vec![
            PathBuf::from(r"C:\art\a.mp3"),
            PathBuf::from(r"C:\art\b.mp3"),
        ];
        assert_eq!(
            step_to(Path::new(r"\\?\C:\art\b.mp3"), &list, -1).as_deref(),
            Some(Path::new(r"C:\art\a.mp3")),
            "the verbatim spelling of the second file steps back to the first, not to the end"
        );
        assert_eq!(
            step_to(Path::new(r"\\?\C:\art\a.mp3"), &list, 1).as_deref(),
            Some(Path::new(r"C:\art\b.mp3")),
            "and forwards the other way round"
        );
    }

    /// Defaults: `Image`/`Video`/`Audio` = `Category`, `Others` = `All`; `as_str` round-trips.
    #[test]
    fn a_pin_walks_everything_unless_it_is_told_otherwise() {
        assert_eq!(DEFAULT_PIN_NAV_IMAGE, PinNavFileTypes::Category);
        assert_eq!(DEFAULT_PIN_NAV_VIDEO, PinNavFileTypes::Category);
        assert_eq!(DEFAULT_PIN_NAV_AUDIO, PinNavFileTypes::Category);
        assert_eq!(DEFAULT_PIN_NAV_OTHERS, PinNavFileTypes::All);
        assert_eq!(PinNavFileTypes::All.as_str(), "all");
        assert_eq!(PinNavFileTypes::Category.as_str(), "category");
    }
}
