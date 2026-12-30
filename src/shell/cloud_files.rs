//! Cloud placeholder files whose content is not on this machine yet.
//!
//! OneDrive, SharePoint, Dropbox and other sync providers (plus tiered/remote volumes) leave a
//! placeholder directory entry; the first real read triggers an unbounded network download
//! (slow, unwanted, billable on metered connections). `needs_download` / `is_remote` detect a
//! placeholder from its directory-entry attributes, so a hover answers no preview instead of
//! reading (and recalling) the file.
//!
//! UNIT: attribute bits are Win32 `FILE_ATTRIBUTE_*` values exposed by
//! `std::fs::Metadata::file_attributes` (`std::os::windows::fs::MetadataExt`).

use std::os::windows::fs::MetadataExt;
use std::path::Path;

/// Win32 `FILE_ATTRIBUTE_*` bits meaning reading the file can trigger a remote/tiered recall.
///
/// - `FILE_ATTRIBUTE_OFFLINE` (`0x1000`): content is in offline/tiered/remote storage.
/// - `FILE_ATTRIBUTE_RECALL_ON_OPEN` (`0x0004_0000`): virtual placeholder; opening recalls it.
/// - `FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS` (`0x0040_0000`): partially local placeholder; data is
///   recalled on first access.
const FILE_ATTRIBUTE_OFFLINE: u32 = 0x0000_1000;
const FILE_ATTRIBUTE_RECALL_ON_OPEN: u32 = 0x0004_0000;
const FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS: u32 = 0x0040_0000;

/// Union of the three recall/offline bits tested by `is_remote`.
const REMOTE_ATTRIBUTES: u32 =
    FILE_ATTRIBUTE_OFFLINE | FILE_ATTRIBUTE_RECALL_ON_OPEN | FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS;

/// Whether reading `path` would have to fetch its content first.
///
/// Reads directory-entry attributes (`std::fs::metadata`), never the file, so this does not start
/// a download.
/// GOTCHA: a `metadata` failure returns `false` (fail-open: unknown is treated as local, so the
/// caller may attempt a preview read).
pub fn needs_download(path: &Path) -> bool {
    let Ok(metadata) = std::fs::metadata(path) else {
        return false;
    };

    is_remote(metadata.file_attributes())
}

/// `needs_download` for attributes a caller already read from one directory entry.
///
/// WHY: one metadata read per hover answers presence, version and cloud state together;
/// `src/formats/head.rs::Facts::needs_download` calls this instead of statting again.
pub(crate) fn is_remote(attributes: u32) -> bool {
    attributes & REMOTE_ATTRIBUTES != 0
}
