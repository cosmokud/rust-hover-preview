//! Common Item Dialog (`#32770`) support: the folder the dialog is showing and the file each item
//! stands for.
//!
//! INVARIANT: no Shell view is registered for a dialog frame and `Shell.Windows()` has no entry for
//! it. `CDM_GETFOLDERPATH`/`CDM_GETFILEPATH`/`CDM_GETSPEC` answer nothing for it,
//! `CDM_GETFOLDERIDLIST` returns a stale folder, so `item_file_path`'s view-position route has no
//! position to ask. Rows are still shell-drawn: UIA `ElementFromPoint` finds a `UIItem` `ListItem`
//! cross-process exactly as in a folder view.
//!
//! Items report a display name only — no path in name, value, or any other property — so the path is
//! the `dialog_folder` joined with the displayed name, accepted only where `normalize_media_path`
//! vouches for the file (see `dialog_item_path`). A search-results pane, a virtual folder, or a
//! truncated name is not a file and stays unanswered.

use windows::Win32::UI::WindowsAndMessaging::{GetDlgItem, GetWindowTextW};

use super::*;

/// Automation id of the address breadcrumb every Common Item Dialog draws
/// (`ReBarWindow32` > `Breadcrumb Parent` > `ToolbarWindow32`), whose `Name` is
/// `"Address: <full folder path>"`.
///
/// WHY a property condition: the shared cache request
/// (`src/shell/explorer_hook/resolver.rs::rebuild_automation_parts`) does not include
/// `AutomationId`, and `FindAllBuildCache` with the condition selects the matching element without
/// one UIA crossing per descendant just to read its id.
pub(super) const THE_BREADCRUMB_AUTOMATION_ID: &str = "1001";

/// Prefix the breadcrumb's `Name` carries before the folder path (`"Address: "`).
///
/// CONTRACT: required, matched ASCII-case-insensitively after trimming, never stripped when absent:
/// automation id `1001` is the address toolbar in an `Open` but the name edit in a `Save As`, so a
/// name without the prefix is not an address (see `address_from_breadcrumb`).
pub(super) const THE_ADDRESS_PREFIX: &str = "Address: ";

/// Cap on descendants examined for the breadcrumb (`count.min(THE_BREADCRUMB_CANDIDATES)`): the
/// subtree is one toolbar deep, and a dialog reporting more is not the shell's automation tree.
pub(super) const THE_BREADCRUMB_CANDIDATES: i32 = 16;

/// The folder the Common Item Dialog `frame` is showing, memoized per frame for `FOLDER_PROBE_MS`.
///
/// WHY memoized: asked twice per hover (`dialog_item_path` for the item path, `place_of_window` in
/// `locations.rs` for the tick's place) and each ask reads another process's window. The TTL plus
/// `ItemResolver::forget_window_views` (`src/shell/explorer_hook/resolver.rs`) cover navigation
/// inside the dialog, which drops the view caches and this memo together.
///
/// ORDER: name field first — once a file is chosen or typed it holds that file's full path and is the
/// latest user statement; then the address breadcrumb, the folder the list is actually showing. A
/// dialog answering neither has no folder and its item hovers stay unanswered.
pub(super) fn dialog_folder(resolver: &mut ItemResolver, frame: isize) -> Option<PathBuf> {
    let frame_window = HWND(frame as *mut core::ffi::c_void);
    if frame_window.is_invalid() {
        return None;
    }

    let kept = resolver
        .dialog_folder
        .as_ref()
        .filter(|memo| {
            memo.frame == frame && memo.read_at.elapsed() < Duration::from_millis(FOLDER_PROBE_MS)
        })
        .map(|memo| memo.answer.clone());
    if let Some(answer) = kept {
        return answer;
    }

    let answer = read_dialog_folder(resolver, frame_window);
    resolver.dialog_folder = Some(DialogFolderMemo {
        frame,
        answer: answer.clone(),
        read_at: Instant::now(),
    });

    answer
}

/// Read one dialog's folder in `dialog_folder`'s order: name field, then breadcrumb.
fn read_dialog_folder(resolver: &ItemResolver, frame: HWND) -> Option<PathBuf> {
    let answer = folder_from_the_name_edit(frame)
        .map(|folder| ("the name field", folder))
        .or_else(|| breadcrumb_folder(resolver, frame).map(|folder| ("the breadcrumb", folder)));

    // Traces which witness answered (name field / breadcrumb / none): the two answer the same
    // question from different places and the trace says which place a resolved folder came from.
    note_pin_click!(
        "dialog folder  witness {}",
        answer
            .as_ref()
            .map(|(witness, folder)| format!("{witness}  in {}", folder.display()))
            .unwrap_or_else(|| "none".to_string()),
    );

    answer.map(|(_, folder)| folder)
}

/// The folder named by the dialog's name edit (`THE_NAME_EDIT_CONTROL_ID`), if any.
///
/// The edit holds what the user typed or chose; after an `Open` that is the chosen file's path, so a
/// file path yields its parent and a directory path yields itself. Read via `GetDlgItem` +
/// `GetWindowTextW` (one call into the dialog's thread) rather than walking its automation tree.
///
/// GOTCHA: text is read into a fixed 1024-`u16` buffer (UTF-16 units); a longer path is silently
/// truncated, so the answer is read from a prefix (typically fails `normalize_existing_path` ->
/// `None`). Input is trimmed and surrounding `"` removed before `is_valid_file_path` and
/// `normalize_existing_path`.
fn folder_from_the_name_edit(frame: HWND) -> Option<PathBuf> {
    unsafe {
        let edit = GetDlgItem(
            frame,
            crate::shell::window_classes::THE_NAME_EDIT_CONTROL_ID,
        )
        .ok()?;
        if edit.is_invalid() {
            return None;
        }

        let mut text = [0u16; 1024];
        let len = GetWindowTextW(edit, &mut text).max(0) as usize;
        let typed = String::from_utf16_lossy(&text[..len.min(text.len())]);
        let typed = typed.trim().trim_matches('"');
        if typed.is_empty() || !is_valid_file_path(typed) {
            return None;
        }

        let path = normalize_existing_path(PathBuf::from(typed))?;
        Some(if path.is_dir() {
            path
        } else {
            path.parent()?.to_path_buf()
        })
    }
}

/// The folder the dialog's address breadcrumb names, where one exists on disk.
///
/// Finds descendants with automation id `1001` under the dialog's UIA root (`ElementFromHandle`),
/// parses each `Name` with `address_from_breadcrumb`, normalizes with `normalize_existing_path`, and
/// keeps only absolute results. The id is the only fact the dialog states without the folder; the
/// toolbar is one element among buttons, list, and navigation pane.
///
/// ORDER: a directory candidate is returned immediately; the first existing non-directory candidate is
/// kept as fallback (`Save As` reuses id `1001` for its name edit) and returned only if no directory
/// candidate is found.
fn breadcrumb_folder(resolver: &ItemResolver, frame: HWND) -> Option<PathBuf> {
    let automation = resolver.automation.as_ref()?;
    let cache = resolver.cache.as_ref()?;

    unsafe {
        let root = automation.ElementFromHandle(frame).ok()?;
        let condition = automation
            .CreatePropertyCondition(
                UIA_AutomationIdPropertyId,
                &VARIANT::from(THE_BREADCRUMB_AUTOMATION_ID),
            )
            .ok()?;
        let found = root
            .FindAllBuildCache(TreeScope_Subtree, &condition, cache)
            .ok()?;
        let count = found.Length().unwrap_or(0);

        let mut folder_that_is_not_there = None;
        for index in 0..count.min(THE_BREADCRUMB_CANDIDATES) {
            let Ok(element) = found.GetElement(index) else {
                continue;
            };
            let Some(name) = element_name(&element) else {
                continue;
            };
            let Some(candidate) = address_from_breadcrumb(&name)
                .and_then(normalize_existing_path)
                .filter(|path| path.is_absolute())
            else {
                continue;
            };

            if candidate.is_dir() {
                return Some(candidate);
            }
            folder_that_is_not_there.get_or_insert(candidate);
        }

        folder_that_is_not_there
    }
}

/// Parse a breadcrumb `Name` into the folder path it names; pure parse, no filesystem stat.
///
/// CONTRACT: `Name` is trimmed; the `THE_ADDRESS_PREFIX` prefix is required and compared
/// ASCII-case-insensitively; the trimmed remainder must pass `is_valid_file_path` (absolute, not a
/// `search-ms:`/`shell:`/`::{` shell path). Without the prefix, `None`: a path typed into the name
/// edit of a `Save As` is not the dialog's address.
pub(super) fn address_from_breadcrumb(name: &str) -> Option<PathBuf> {
    let name = name.trim();
    let head = name.get(..THE_ADDRESS_PREFIX.len())?;
    if !head.eq_ignore_ascii_case(THE_ADDRESS_PREFIX) {
        return None;
    }

    let path = name.get(THE_ADDRESS_PREFIX.len()..)?.trim();
    if !is_valid_file_path(path) {
        return None;
    }

    Some(PathBuf::from(path))
}

/// The file a Common Item Dialog `item` stands for in `window.frame`, or `None`.
///
/// ORDER (three witnesses):
/// - `item.name` is itself a whole path (`resolve_media_path_from_text`) — taken as given;
/// - the `dialog_folder` joined with the displayed name (`item_path_in_folder`) — gated by
///   `normalize_media_path` (exists, is a file, not cloud placeholder, enabled kind or custom
///   preset);
/// - hidden-extension listing inside `item_path_in_folder`: a name with no extension matching
///   exactly one media file by stem (`holiday` -> `holiday.mp4`); a second media file -> `None`.
///
/// CONTRACT: empty names and `is_container_name` names answer `None` before the folder lookup. A
/// name nothing vouches for stays unanswered — the dialog shows a display name and hides extensions,
/// so a name is a hint, and a preview of the wrong file is worse than none.
pub(super) fn dialog_item_path(
    resolver: &mut ItemResolver,
    window: &ItemWindow,
    item: &HoveredItem,
) -> Option<PathBuf> {
    // Re-checked here because a tick that classified a dialog while the switch was on must answer
    // `None` once `Preview Settings → General → Enable in Browse Dialogs` is turned off: the dialog
    // is then no listing (see `app::seam::browse_dialog_previews`, `a_dialog_is_previewed`).
    if !crate::app::seam::browse_dialog_previews() {
        return None;
    }
    if let Some(path) = resolve_media_path_from_text(&item.name) {
        return Some(path);
    }

    let name = item.name.trim();
    if name.is_empty() || is_container_name(name) {
        return None;
    }

    let folder = dialog_folder(resolver, window.frame)?;
    let answer = item_path_in_folder(&folder, name);

    // Traces display name, folder, and resulting path (`-` when unanswered: a folder, or a
    // no-extension name belonging to no single file), so a pin trace tells which row was asked.
    note_pin_click!(
        "dialog item  {}  in {}  -> {}",
        name,
        folder.display(),
        answer
            .as_deref()
            .map_or_else(|| "-".to_string(), |path| path.display().to_string()),
    );

    answer
}

/// The file a dialog item's `name` stands for in `folder`.
///
/// Split from `dialog_item_path` so the folder+name rule is testable without a window. ORDER:
/// 1. `folder.join(name).is_dir()` -> `None` (a folder row must not fall through to a stem match of
///    a sibling file);
/// 2. `normalize_media_path(folder.join(name))` -> the exact file if previewable;
/// 3. `Path::new(name)` has an extension -> `None` (never stem-search another file);
/// 4. `sole_media_file_of_stem(folder, name)`.
pub(super) fn item_path_in_folder(folder: &Path, name: &str) -> Option<PathBuf> {
    // A folder row is not a file and must not fall through to a stem match of a sibling file.
    if folder.join(name).is_dir() {
        return None;
    }

    if let Some(path) = normalize_media_path(folder.join(name)) {
        return Some(path);
    }

    // An explicit extension forbids the stem search: `holiday.mp4` is that exact file or nothing.
    if Path::new(name).extension().is_some() {
        return None;
    }

    sole_media_file_of_stem(folder, name)
}

/// The sole previewable file in `folder` whose stem equals `name` ASCII-case-insensitively, else
/// `None`.
///
/// CONTRACT: stem is the part before the last `.` (whole name when none); an entry whose stem matches
/// must pass `normalize_media_path`, so a non-media file of that stem is ignored, while a second
/// previewable candidate returns `None` (ambiguous name). `read_dir` failure -> `None`.
fn sole_media_file_of_stem(folder: &Path, name: &str) -> Option<PathBuf> {
    let mut found: Option<PathBuf> = None;

    for entry in std::fs::read_dir(folder).ok()? {
        let Ok(entry) = entry else {
            continue;
        };
        let file_name = entry.file_name();
        let Some(entry_name) = file_name.to_str() else {
            continue;
        };
        let stem = entry_name
            .rsplit_once('.')
            .map_or(entry_name, |(stem, _)| stem);
        if !stem.eq_ignore_ascii_case(name) {
            continue;
        }

        let Some(path) = normalize_media_path(entry.path()) else {
            continue;
        };
        // Second previewable candidate: ambiguous stem -> None.
        if found.is_some() {
            return None;
        }
        found = Some(path);
    }

    found
}
